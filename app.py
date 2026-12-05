
import os
import json
import secrets
import hashlib
import re

from datetime import datetime
from functools import wraps
from contextlib import contextmanager
from io import BytesIO

import psycopg2
from psycopg2.extras import DictCursor

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, flash, send_file, abort, make_response
)

from werkzeug.middleware.proxy_fix import ProxyFix

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# =========================================================
# 기본 설정
# =========================================================

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()

if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL 환경변수가 설정되지 않았습니다.")

if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace(
        "postgres://", "postgresql://", 1
    )

DEVICE_COOKIE = "ai_survey_device"
COOKIE_MAX_AGE = 60 * 60 * 24 * 365

app = Flask(__name__)

app.secret_key = os.environ.get("FLASK_SECRET_KEY", "")

if not app.secret_key:
    raise RuntimeError("FLASK_SECRET_KEY 환경변수가 설정되지 않았습니다.")

app.wsgi_app = ProxyFix(
    app.wsgi_app,
    x_for=1,
    x_proto=1,
    x_host=1
)

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get(
        "COOKIE_SECURE", "true"
    ).lower() == "true",
    MAX_CONTENT_LENGTH=2 * 1024 * 1024,
)


# =========================================================
# 설문 항목 및 Excel 출력
# 내부 저장 키는 기존 데이터 호환을 위해 유지
# =========================================================

QUESTIONS = [
    ("name", "응답자 이름"),
    ("age", "나이"),
    ("phone", "연락처"),
    ("privacy_consent", "개인정보 수집·이용 동의"),

    ("q1", "Q1. AI에 대한 인식"),
    ("q2_use", "Q2. AI 사용 여부"),
    ("q2_frequency", "Q2-1. AI 사용 빈도"),
    ("q3_purpose", "Q2-2. AI 사용 목적"),
    ("q3_other", "Q2-2. 기타 사용 목적"),

    ("q4_trust", "Q3. AI 답변 신뢰도"),
    ("q5_workplace", "Q4. 직장 및 업계의 AI 활용"),
    ("q6_news", "Q5. AI 관련 뉴스 경험"),
    ("q6_positive", "Q5. 긍정적인 사례"),
    ("q6_negative", "Q5. 부정적인 사례"),

    ("q7_impact", "Q6. AI의 일자리 영향"),
    ("q7_reason", "Q6. 일자리 영향에 대한 이유"),

    ("q8_importance", "Q7. 취업 시 AI 활용 능력의 중요성"),

    ("q9_intent", "Q8. AI 활동 참여 의향"),
    ("q9_reason", "Q8. 참여 이유"),
    ("q9_field", "Q8. 희망 경험 분야"),

    ("q10_opinion", "Q9. AI 교육 및 프로젝트에 대한 의견"),
]


# =========================================================
# 선택지 검증
# =========================================================

ALLOWED_CHOICES = {
    "q1": [
        "매우 긍정적이다",
        "긍정적인 편이다",
        "보통이다",
        "부정적인 편이다",
        "매우 부정적이다",
        "별다른 생각이 없다"
    ],

    "q2_use": [
        "현재 사용하고 있다",
        "사용한 적은 있지만 현재는 사용하지 않는다",
        "사용해 본 적이 없다"
    ],

    "q2_frequency": [
        "거의 매일",
        "주 3~4회",
        "주 1~2회",
        "월 1~3회",
        "필요할 때만 사용"
    ],

    "q3_purpose": [
        "정보 검색 및 자료 조사",
        "문서 작성 및 요약",
        "업무 효율화",
        "코딩 및 프로그램 제작",
        "학습 및 자기계발",
        "이미지 및 콘텐츠 제작",
        "번역 및 외국어",
        "기타"
    ],

    "q4_trust": [
        "전혀 신뢰하지 않는다",
        "별로 신뢰하지 않는다",
        "보통이다",
        "어느 정도 신뢰한다",
        "매우 신뢰한다"
    ],

    "q5_workplace": [
        "매우 적극적으로 활용한다",
        "어느 정도 활용한다",
        "일부 업무에서만 활용한다",
        "거의 활용하지 않는다",
        "전혀 활용하지 않는다",
        "잘 모르겠다"
    ],

    "q6_news": [
        "긍정적인 뉴스와 부정적인 뉴스를 모두 접했다",
        "긍정적인 뉴스만 접했다",
        "부정적인 뉴스만 접했다",
        "관련 뉴스를 접한 기억이 없다"
    ],

    "q7_impact": [
        "기존 일자리가 상당 부분 감소할 것이다",
        "일부 직무가 대체되지만 새로운 직무도 생길 것이다",
        "기존 업무의 효율성이 높아질 것이다",
        "새로운 산업과 일자리가 더 많이 만들어질 것이다",
        "큰 영향은 없을 것이다",
        "잘 모르겠다"
    ],

    "q8_importance": [
        "매우 중요해질 것이다",
        "어느 정도 중요해질 것이다",
        "현재와 비슷할 것이다",
        "별로 중요하지 않을 것이다",
        "전혀 중요하지 않을 것이다"
    ],

    "q9_intent": [
        "적극적으로 참여하고 싶다",
        "기회가 있다면 참여하고 싶다",
        "구체적인 내용에 따라 결정하겠다",
        "별로 관심이 없다",
        "참여할 의향이 없다"
    ]
}

REQUIRED_FIELDS = [
    "q1",
    "q2_use",
    "q4_trust",
    "q5_workplace",
    "q6_news",
    "q7_impact",
    "q8_importance",
    "q9_intent"
]


PURPOSE_LIMIT = 8

TEXT_LIMITS = {
    "q3_other": 500,
    "q6_positive": 2000,
    "q6_negative": 2000,
    "q7_reason": 2000,
    "q9_reason": 2000,
    "q9_field": 1000,
    "q10_opinion": 3000
}


# =========================================================
# PostgreSQL 연결
# =========================================================

class DBConnection:

    def __init__(self, con):
        self.con = con
        self.cur = con.cursor(cursor_factory=DictCursor)

    def execute(self, sql, params=None):
        self.cur.execute(sql, params or ())
        return self.cur

    def close(self):
        self.cur.close()


@contextmanager
def connect():

    raw = psycopg2.connect(
        DATABASE_URL,
        connect_timeout=10
    )

    db = DBConnection(raw)

    try:
        with raw:
            yield db
    finally:
        db.close()
        raw.close()


# =========================================================
# DB 테이블 생성
# =========================================================

def init_db():

    with connect() as con:

        con.execute("""
            CREATE TABLE IF NOT EXISTS public_responses(
                id BIGINT GENERATED BY DEFAULT AS IDENTITY
                    PRIMARY KEY,
                device_hash TEXT NOT NULL UNIQUE,
                submitted_at TEXT NOT NULL,
                answers TEXT NOT NULL
            )
        """)

        con.execute("""
            CREATE TABLE IF NOT EXISTS survey_settings(
                id INTEGER PRIMARY KEY CHECK(id=1),
                active INTEGER NOT NULL DEFAULT 1
            )
        """)

        con.execute("""
            INSERT INTO survey_settings(id, active)
            VALUES(1, 1)
            ON CONFLICT (id) DO NOTHING
        """)


# =========================================================
# CSRF
# =========================================================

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

        if (
            not supplied
            or not expected
            or not secrets.compare_digest(
                supplied, expected
            )
        ):
            abort(
                400,
                "요청이 만료되었습니다. 페이지를 새로고침한 뒤 다시 시도해 주세요."
            )


# =========================================================
# 보안 헤더
# =========================================================

@app.after_request
def security_headers(response):

    response.headers.setdefault(
        "X-Content-Type-Options", "nosniff"
    )

    response.headers.setdefault(
        "X-Frame-Options", "DENY"
    )

    response.headers.setdefault(
        "Referrer-Policy",
        "strict-origin-when-cross-origin"
    )

    response.headers.setdefault(
        "Permissions-Policy",
        "camera=(), microphone=(), geolocation=()"
    )

    if request.is_secure:
        response.headers.setdefault(
            "Strict-Transport-Security",
            "max-age=31536000; includeSubDomains"
        )

    return response


# =========================================================
# 관리자 권한
# =========================================================

def admin_only(fn):

    @wraps(fn)
    def wrapped(*args, **kwargs):

        if not session.get("admin"):
            return redirect(
                url_for("login", next=request.path)
            )

        return fn(*args, **kwargs)

    return wrapped


# =========================================================
# 기기별 중복 응답 방지
# =========================================================

def get_device_id():

    return request.cookies.get(
        DEVICE_COOKIE, ""
    ).strip()


def device_hash(device_id):

    return hashlib.sha256(
        device_id.encode("utf-8")
    ).hexdigest()


def attach_device_cookie(response, device_id):

    if device_id:

        response.set_cookie(
            DEVICE_COOKIE,
            device_id,
            max_age=COOKIE_MAX_AGE,
            httponly=True,
            secure=app.config["SESSION_COOKIE_SECURE"],
            samesite="Lax",
            path="/"
        )

    return response


# =========================================================
# 응답값 검증
# =========================================================

def clean_text(form, key):

    value = form.get(key, "").strip()

    limit = TEXT_LIMITS.get(key, 3000)

    if len(value) > limit:
        raise ValueError(
            f"{key} 항목은 {limit}자 이내로 입력해 주세요."
        )

    return value


def validate_respondent_info(form):

    name = form.get("name", "").strip()
    age_text = form.get("age", "").strip()
    phone = form.get("phone", "").strip()
    consent = form.get("privacy_consent", "")

    if not name:
        return None, "이름을 입력해 주세요."

    if len(name) > 30:
        return None, "이름은 30자 이내로 입력해 주세요."

    if not age_text.isdigit():
        return None, "나이를 숫자로 입력해 주세요."

    age = int(age_text)

    if age < 1 or age > 120:
        return None, "나이는 1~120 사이로 입력해 주세요."

    phone_digits = re.sub(r"\D", "", phone)

    if not 9 <= len(phone_digits) <= 15:
        return None, "연락처를 올바르게 입력해 주세요."

    if consent != "yes":
        return None, (
            "개인정보 수집 및 이용에 동의해야 제출할 수 있습니다."
        )

    return {
        "name": name,
        "age": age,
        "phone": phone,
        "privacy_consent": "동의"
    }, None


def validate_survey(form):

    a = {}

    # 객관식 필수 문항
    for key in REQUIRED_FIELDS:

        value = form.get(key, "").strip()

        if not value:
            raise ValueError("필수 문항에 답변해 주세요.")

        if value not in ALLOWED_CHOICES[key]:
            raise ValueError(
                "유효하지 않은 선택지가 포함되어 있습니다."
            )

        a[key] = value

    # Q2 조건부 문항
    usage = a["q2_use"]

    if usage == "사용해 본 적이 없다":

        a["q2_frequency"] = ""
        a["q3_purpose"] = []
        a["q3_other"] = ""

    else:

        frequency = form.get(
            "q2_frequency", ""
        ).strip()

        if frequency not in ALLOWED_CHOICES["q2_frequency"]:
            raise ValueError(
                "Q2-1 사용 빈도를 선택해 주세요."
            )

        purposes = form.getlist("q3_purpose")

        if len(purposes) > PURPOSE_LIMIT:
            raise ValueError(
                "Q2-2 선택 항목을 확인해 주세요."
            )

        if any(
            p not in ALLOWED_CHOICES["q3_purpose"]
            for p in purposes
        ):
            raise ValueError(
                "Q2-2에 유효하지 않은 항목이 포함되어 있습니다."
            )

        a["q2_frequency"] = frequency
        a["q3_purpose"] = purposes
        a["q3_other"] = clean_text(form, "q3_other")

    # 선택형이 아닌 서술형 문항
    for key in TEXT_LIMITS:

        if key not in a:
            a[key] = clean_text(form, key)

    return a


# =========================================================
# 메인 페이지
# =========================================================

@app.get("/")
def home():

    return redirect(url_for("take_survey"))


# =========================================================
# 설문 페이지
# =========================================================

@app.route("/survey", methods=["GET", "POST"])
def take_survey():

    device_id = get_device_id()
    new_device = not device_id

    if new_device:
        device_id = secrets.token_urlsafe(32)

    with connect() as con:

        active = con.execute(
            """
            SELECT active
            FROM survey_settings
            WHERE id=1
            """
        ).fetchone()["active"]

        prior = None

        if not new_device:

            prior = con.execute(
                """
                SELECT id
                FROM public_responses
                WHERE device_hash=%s
                """,
                (device_hash(device_id),)
            ).fetchone()

    if not active:

        response = make_response(
            render_template(
                "complete.html",
                closed=True,
                already=False
            )
        )

        return (
            attach_device_cookie(response, device_id)
            if new_device else response
        )

    if prior:

        response = make_response(
            render_template(
                "complete.html",
                already=True,
                closed=False
            )
        )

        return (
            attach_device_cookie(response, device_id)
            if new_device else response
        )

    # -----------------------------------------------------
    # POST: 설문 제출
    # -----------------------------------------------------

    if request.method == "POST":

        if new_device:

            response = make_response(
                redirect(url_for("take_survey"))
            )

            return attach_device_cookie(
                response, device_id
            )

        respondent, error = validate_respondent_info(
            request.form
        )

        if error:

            flash(error)

            return make_response(
                render_template("survey.html")
            )

        try:

            a = validate_survey(request.form)

        except ValueError as e:

            flash(str(e))

            return make_response(
                render_template("survey.html")
            )

        a.update(respondent)

        # PostgreSQL 저장
        try:

            with connect() as con:

                con.execute(
                    """
                    INSERT INTO public_responses(
                        device_hash,
                        submitted_at,
                        answers
                    )
                    VALUES(%s, %s, %s)
                    """,
                    (
                        device_hash(device_id),

                        datetime.now().astimezone().isoformat(
                            timespec="seconds"
                        ),

                        json.dumps(
                            a,
                            ensure_ascii=False
                        )
                    )
                )

        except psycopg2.IntegrityError:

            response = make_response(
                render_template(
                    "complete.html",
                    already=True,
                    closed=False
                )
            )

            return response

        return render_template(
            "complete.html",
            already=False,
            closed=False
        )

    # -----------------------------------------------------
    # GET: 설문 화면
    # -----------------------------------------------------

    response = make_response(
        render_template("survey.html")
    )

    return (
        attach_device_cookie(response, device_id)
        if new_device else response
    )


# =========================================================
# 관리자 로그인
# =========================================================

@app.route("/admin/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        password = os.environ.get(
            "SURVEY_ADMIN_PASSWORD", ""
        )

        if (
            password
            and secrets.compare_digest(
                request.form.get("password", ""),
                password
            )
        ):

            session.clear()

            session["admin"] = True
            session["csrf"] = secrets.token_urlsafe(32)

            return redirect(url_for("dashboard"))

        flash(
            "비밀번호가 올바르지 않거나 서버 비밀번호가 설정되지 않았습니다."
        )

    return render_template("login.html")


# =========================================================
# 관리자 로그아웃
# =========================================================

@app.get("/admin/logout")
def logout():

    session.clear()

    return redirect(url_for("login"))


# =========================================================
# 관리자 대시보드
# =========================================================


@app.route("/admin", methods=["GET", "POST"])
@admin_only
def dashboard():

    if request.method == "POST":

        active = (
            1 if request.form.get("active") == "1" else 0
        )

        with connect() as con:
            con.execute(
                """
                UPDATE survey_settings
                SET active=%s
                WHERE id=1
                """,
                (active,)
            )

        flash("설문 공개 상태를 변경했습니다.")

    with connect() as con:

        total = con.execute(
            """
            SELECT COUNT(*)
            FROM public_responses
            """
        ).fetchone()[0]

        latest = con.execute(
            """
            SELECT submitted_at
            FROM public_responses
            ORDER BY id DESC
            LIMIT 1
            """
        ).fetchone()

        active = con.execute(
            """
            SELECT active
            FROM survey_settings
            WHERE id=1
            """
        ).fetchone()[0]

        rows = con.execute(
            """
            SELECT id, submitted_at, answers
            FROM public_responses
            ORDER BY id DESC
            """
        ).fetchall()

    response_list = []

    for row in rows:

        answers = json.loads(row["answers"])

        response_list.append({
            "id": row["id"],
            "submitted_at": row["submitted_at"],
            "answers": answers
        })

    return render_template(
        "admin.html",
        total=total,
        latest=latest[0] if latest else "—",
        active=active,
        rows=response_list,
        public_url=(
            request.url_root.rstrip("/")
            + url_for("take_survey")
        )
    )


# =========================================================
# 응답 개별 삭제
# =========================================================

@app.post("/admin/delete/<int:response_id>")
@admin_only
def delete_response(response_id):

    with connect() as con:

        result = con.execute(
            """
            DELETE FROM public_responses
            WHERE id=%s
            RETURNING id
            """,
            (response_id,)
        ).fetchone()

    if result:

        flash(
            "응답 데이터가 삭제되었습니다. "
            "해당 기기는 설문에 다시 참여할 수 있습니다."
        )

    else:

        flash("삭제할 응답 데이터를 찾을 수 없습니다.")

    return redirect(url_for("dashboard"))



# =========================================================
# Excel 다운로드
# =========================================================

@app.get("/admin/export")
@admin_only
def export():

    with connect() as con:

        rows = con.execute(
            """
            SELECT submitted_at, answers
            FROM public_responses
            ORDER BY submitted_at DESC
            """
        ).fetchall()

    wb = Workbook()

    ws = wb.active
    ws.title = "설문 응답"

    headers = (
        ["제출 시각"]
        + [label for _, label in QUESTIONS]
    )

    ws.append(headers)

    for c in ws[1]:

        c.font = Font(
            bold=True,
            color="FFFFFF"
        )

        c.fill = PatternFill(
            "solid",
            fgColor="263B63"
        )

        c.alignment = Alignment(
            wrap_text=True,
            vertical="center"
        )

    for r in rows:

        a = json.loads(r["answers"])

        vals = [r["submitted_at"]]

        for key, _ in QUESTIONS:

            value = a.get(key, "")

            if isinstance(value, list):
                value = ", ".join(value)

            vals.append(value)

        ws.append(vals)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for col in ws.columns:

        letter = col[0].column_letter

        ws.column_dimensions[letter].width = min(
            max(
                14,
                max(
                    len(str(c.value or ""))
                    for c in col
                ) + 2
            ),
            38
        )

    for row in ws.iter_rows(min_row=2):

        for c in row:

            c.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

    out = BytesIO()

    wb.save(out)
    out.seek(0)

    return send_file(
        out,
        as_attachment=True,
        download_name="AI_survey_results.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# =========================================================
# 상태 확인
# =========================================================

@app.get("/health")
def health():

    return {"status": "ok"}, 200


# =========================================================
# DB 초기화 및 서버 실행
# =========================================================

init_db()


if __name__ == "__main__":

    from waitress import serve

    serve(
        app,
        host="0.0.0.0",
        port=int(os.environ.get("PORT", "5000"))
    )
