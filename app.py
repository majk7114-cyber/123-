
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
    raise RuntimeError(
        "FLASK_SECRET_KEY 환경변수가 설정되지 않았습니다."
    )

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
# =========================================================

QUESTIONS = [
    ("name", "응답자 이름"),
    ("age", "연령대"),
    ("phone", "연락처"),
    ("privacy_consent", "개인정보 수집·이용 동의"),
    ("education_consent", "교육 및 프로젝트 안내 수신 동의"),

    ("q1_perception", "Q1. AI에 대한 인식"),
    ("q1_perception_other", "Q1. 기타 의견"),

    ("q2_frequency", "Q2. AI 사용 빈도"),
    ("q2_purpose", "Q2. AI 활용 목적"),
    ("q2_purpose_other", "Q2. 기타 활용 목적"),

    ("q3_impact", "Q3. AI의 사회적 영향"),
    ("q3_impact_other", "Q3. 기타 의견"),

    ("q4_importance", "Q4. AI 활용 능력의 중요성"),

    ("q5_learning", "Q5. AI 교육 및 프로젝트 학습 희망 분야"),
    ("q5_learning_other", "Q5. 기타 학습 희망 분야"),

    ("q6_intent", "Q6. 교육 및 프로젝트 참여 의향"),

    ("q7_opinion", "Q7. 자유 의견"),
]


# =========================================================
# 선택지 검증
# =========================================================

ALLOWED_CHOICES = {

    "q1_perception": [
        "매우 긍정적이며 미래에 큰 도움이 될 것 같다",
        "긍정적이며 다양한 분야에서 활용될 것 같다",
        "기대와 우려가 모두 존재한다",
        "일자리 감소 및 인간의 역할 축소가 우려된다",
        "개인정보 및 정보 신뢰성 문제가 우려된다",
        "아직 AI에 대해 잘 모르거나 판단하기 어렵다",
        "기타"
    ],

    "q2_frequency": [
        "매일 사용한다",
        "주 3~4회 사용한다",
        "주 1~2회 사용한다",
        "가끔 사용한다",
        "사용해 본 적은 있지만 현재는 사용하지 않는다",
        "사용해 본 적이 없다"
    ],

    "q2_purpose": [
        "정보 검색 및 자료 조사",
        "문서 작성 및 요약",
        "업무 및 학습 보조",
        "코딩 및 프로그램 개발",
        "이미지·영상·콘텐츠 제작",
        "데이터 분석 및 업무 자동화",
        "아이디어 및 기획",
        "기타",
        "아직 활용 목적이 없다"
    ],

    "q3_impact": [
        "업무 자동화로 생산성과 효율성이 높아질 것이다",
        "AI를 활용하는 사람과 그렇지 않은 사람의 경쟁력 차이가 커질 것이다",
        "기존 일자리와 직업이 AI로 대체될 것이다",
        "AI와 인간이 협업하는 새로운 업무 형태가 확대될 것이다",
        "AI를 활용한 새로운 직업과 사업 기회가 증가할 것이다",
        "교육과 학습 방식이 크게 변화할 것이다",
        "개인정보 및 AI 결과물의 신뢰성 문제가 커질 것이다",
        "사회 전반에 긍정적인 변화보다 부정적인 영향이 클 것이다",
        "아직 AI가 사회에 미칠 영향을 판단하기 어렵다",
        "기타"
    ],

    "q4_importance": [
        "매우 중요하다",
        "중요한 편이다",
        "보통이다",
        "별로 중요하지 않다",
        "전혀 중요하지 않다"
    ],

    "q5_learning": [
        "ChatGPT, Gemini 등 AI 도구의 실전 활용법",
        "AI를 활용한 업무 자동화",
        "데이터 분석 및 업무 효율화",
        "코딩 없이 서비스 및 시스템 만들기",
        "AI를 활용한 콘텐츠 제작",
        "취업 포트폴리오 제작",
        "기업 업무 문제 해결 프로젝트",
        "기타"
    ],

    "q6_intent": [
        "적극적으로 참여하고 싶다",
        "관심이 있으며 구체적인 내용을 보고 결정하고 싶다",
        "무료라면 참여하고 싶다",
        "시간과 비용에 따라 결정하고 싶다",
        "현재는 참여 의향이 없다"
    ]
}


# 필수 단일 선택 문항

REQUIRED_FIELDS = [
    "q2_frequency",
    "q4_importance",
    "q6_intent"
]


# 필수 복수 선택 문항

REQUIRED_MULTI_FIELDS = [
    "q1_perception",
    "q2_purpose",
    "q3_impact",
    "q5_learning"
]


# 복수 선택 최대 개수

MULTI_LIMITS = {
    "q1_perception": 7,
    "q2_purpose": 9,
    "q3_impact": 10,
    "q5_learning": 8
}


# 텍스트 입력 제한

TEXT_LIMITS = {
    "q1_perception_other": 300,
    "q2_purpose_other": 300,
    "q3_impact_other": 300,
    "q5_learning_other": 300,
    "q7_opinion": 3000
}


# 개인정보 선택지

ALLOWED_AGES = [
    "10대",
    "20대",
    "30대",
    "40대",
    "50대",
    "60대 이상"
]


# =========================================================
# PostgreSQL 연결
# =========================================================

class DBConnection:

    def __init__(self, con):
        self.con = con
        self.cur = con.cursor(
            cursor_factory=DictCursor
        )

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
# 기존 테이블 및 데이터 유지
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

        supplied = request.form.get(
            "csrf_token", ""
        )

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
                url_for(
                    "login",
                    next=request.path
                )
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
# 텍스트 검증
# =========================================================

def clean_text(form, key):

    value = form.get(key, "").strip()

    limit = TEXT_LIMITS.get(key, 3000)

    if len(value) > limit:

        raise ValueError(
            f"{key} 항목은 {limit}자 이내로 입력해 주세요."
        )

    return value


# =========================================================
# 개인정보 검증
# 개인정보 입력은 선택사항
# =========================================================

def validate_respondent_info(form):

    name = form.get("name", "").strip()
    age = form.get("age", "").strip()
    phone = form.get("phone", "").strip()

    privacy_consent = (
        form.get("privacy_consent") == "yes"
    )

    education_consent = (
        form.get("education_consent") == "yes"
    )

    if len(name) > 50:
        return None, "이름은 50자 이내로 입력해 주세요."

    if age and age not in ALLOWED_AGES:
        return None, "연령대 선택이 올바르지 않습니다."

    phone_digits = re.sub(r"\D", "", phone)

    if phone and not 9 <= len(phone_digits) <= 15:
        return None, "연락처를 올바르게 입력해 주세요."

    has_personal_info = bool(
        name or age or phone
    )

    # 개인정보를 입력했으면 개인정보 동의 필요
    if has_personal_info and not privacy_consent:

        return None, (
            "개인정보를 입력하려면 개인정보 수집 및 이용에 동의해야 합니다. "
            "동의하지 않으려면 개인정보 입력란을 비워 주세요."
        )

    # 안내 수신 동의에는 연락처 및 개인정보 동의 필요
    if education_consent:

        if not privacy_consent:
            return None, (
                "교육 안내를 받으려면 개인정보 수집 및 이용에도 동의해야 합니다."
            )

        if not phone:
            return None, (
                "교육 안내 수신을 위해 연락처를 입력해 주세요."
            )

    return {
        "name": name if privacy_consent else "",
        "age": age if privacy_consent else "",
        "phone": phone if privacy_consent else "",
        "privacy_consent": (
            "동의" if privacy_consent else "미동의"
        ),
        "education_consent": (
            "동의" if education_consent else "미동의"
        )
    }, None


# =========================================================
# 단일 선택 검증
# =========================================================

def validate_single_choice(form, key):

    value = form.get(key, "").strip()

    if not value:
        raise ValueError(
            "필수 문항에 답변해 주세요."
        )

    if value not in ALLOWED_CHOICES[key]:

        raise ValueError(
            "유효하지 않은 선택지가 포함되어 있습니다."
        )

    return value


# =========================================================
# 복수 선택 검증
# =========================================================

def validate_multiple_choice(form, key):

    values = form.getlist(key)

    allowed = ALLOWED_CHOICES[key]
    limit = MULTI_LIMITS[key]

    if not values:

        raise ValueError(
            "필수 문항의 선택 항목을 하나 이상 선택해 주세요."
        )

    if len(values) > limit:

        raise ValueError(
            "선택 가능한 항목 수를 초과했습니다."
        )

    if len(values) != len(set(values)):

        raise ValueError(
            "중복 선택 항목이 포함되어 있습니다."
        )

    if any(value not in allowed for value in values):

        raise ValueError(
            "유효하지 않은 선택지가 포함되어 있습니다."
        )

    return values


# =========================================================
# 설문 응답값 검증
# 신규 Q1~Q7 구조
# =========================================================

def validate_survey(form):

    a = {}

    # -----------------------------------------------------
    # Q1 AI 인식
    # -----------------------------------------------------

    a["q1_perception"] = validate_multiple_choice(
        form, "q1_perception"
    )

    a["q1_perception_other"] = clean_text(
        form, "q1_perception_other"
    )

    # -----------------------------------------------------
    # Q2 AI 사용 빈도 및 목적
    # -----------------------------------------------------

    a["q2_frequency"] = validate_single_choice(
        form, "q2_frequency"
    )

    a["q2_purpose"] = validate_multiple_choice(
        form, "q2_purpose"
    )

    a["q2_purpose_other"] = clean_text(
        form, "q2_purpose_other"
    )

    # -----------------------------------------------------
    # Q3 AI의 사회적 영향
    # -----------------------------------------------------

    a["q3_impact"] = validate_multiple_choice(
        form, "q3_impact"
    )

    a["q3_impact_other"] = clean_text(
        form, "q3_impact_other"
    )

    # -----------------------------------------------------
    # Q4 AI 활용 능력의 중요성
    # -----------------------------------------------------

    a["q4_importance"] = validate_single_choice(
        form, "q4_importance"
    )

    # -----------------------------------------------------
    # Q5 AI 교육 및 프로젝트 학습 희망 분야
    # -----------------------------------------------------

    a["q5_learning"] = validate_multiple_choice(
        form, "q5_learning"
    )

    a["q5_learning_other"] = clean_text(
        form, "q5_learning_other"
    )

    # -----------------------------------------------------
    # Q6 교육 및 프로젝트 참여 의향
    # -----------------------------------------------------

    a["q6_intent"] = validate_single_choice(
        form, "q6_intent"
    )

    # -----------------------------------------------------
    # Q7 자유 의견
    # -----------------------------------------------------

    a["q7_opinion"] = clean_text(
        form, "q7_opinion"
    )

    return a


# =========================================================
# 메인 페이지
# =========================================================

@app.get("/")
def home():

    return redirect(
        url_for("take_survey")
    )


# =========================================================
# 설문 페이지
# =========================================================

@app.route("/survey", methods=["GET", "POST"])
def take_survey():

    device_id = get_device_id()

    new_device = not device_id

    if new_device:

        device_id = secrets.token_urlsafe(32)

    # -----------------------------------------------------
    # 설문 공개 여부 및 기존 응답 확인
    # -----------------------------------------------------

    with connect() as con:

        setting = con.execute(
            """
            SELECT active
            FROM survey_settings
            WHERE id=1
            """
        ).fetchone()

        active = setting["active"]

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

    # -----------------------------------------------------
    # 설문 종료
    # -----------------------------------------------------

    if not active:

        response = make_response(
            render_template(
                "complete.html",
                closed=True,
                already=False
            )
        )

        if new_device:
            attach_device_cookie(
                response, device_id
            )

        return response

    # -----------------------------------------------------
    # 이미 참여한 기기
    # -----------------------------------------------------

    if prior:

        response = make_response(
            render_template(
                "complete.html",
                already=True,
                closed=False
            )
        )

        if new_device:
            attach_device_cookie(
                response, device_id
            )

        return response

    # -----------------------------------------------------
    # POST: 설문 제출
    # -----------------------------------------------------

    if request.method == "POST":

        # 최초 방문 기기의 쿠키 발급
        if new_device:

            response = make_response(
                redirect(
                    url_for("take_survey")
                )
            )

            return attach_device_cookie(
                response, device_id
            )

        # 개인정보 검증
        respondent, error = validate_respondent_info(
            request.form
        )

        if error:

            flash(error)

            return make_response(
                render_template("survey.html")
            )

        # 설문 검증
        try:

            answers = validate_survey(
                request.form
            )

        except ValueError as e:

            flash(str(e))

            return make_response(
                render_template("survey.html")
            )

        # 개인정보 및 동의 정보 결합
        answers.update(respondent)

        # -------------------------------------------------
        # PostgreSQL 저장
        # -------------------------------------------------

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
                            answers,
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

    if new_device:

        attach_device_cookie(
            response, device_id
        )

    return response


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

            next_url = request.args.get("next", "")

            if (
                next_url.startswith("/")
                and not next_url.startswith("//")
            ):
                return redirect(next_url)

            return redirect(
                url_for("dashboard")
            )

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

    return redirect(
        url_for("login")
    )


# =========================================================
# 관리자 대시보드
# =========================================================

@app.route("/admin", methods=["GET", "POST"])
@admin_only
def dashboard():

    # -----------------------------------------------------
    # 설문 공개 상태 변경
    # -----------------------------------------------------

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

        flash(
            "설문 공개 상태를 변경했습니다."
        )

    # -----------------------------------------------------
    # 통계 및 응답 조회
    # -----------------------------------------------------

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

    # -----------------------------------------------------
    # 응답 데이터 변환
    # -----------------------------------------------------

    response_list = []

    for row in rows:

        answers = json.loads(
            row["answers"]
        )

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

        flash(
            "삭제할 응답 데이터를 찾을 수 없습니다."
        )

    return redirect(
        url_for("dashboard")
    )


# =========================================================
# Excel 다운로드
# 신규 Q1~Q7 구조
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

    # -----------------------------------------------------
    # 헤더 디자인
    # -----------------------------------------------------

    for cell in ws[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="263B63"
        )

        cell.alignment = Alignment(
            wrap_text=True,
            vertical="center"
        )

    ws.row_dimensions[1].height = 32

    # -----------------------------------------------------
    # 응답 데이터 입력
    # -----------------------------------------------------

    for row in rows:

        answers = json.loads(
            row["answers"]
        )

        values = [
            row["submitted_at"]
        ]

        for key, _ in QUESTIONS:

            value = answers.get(key, "")

            if isinstance(value, list):

                value = ", ".join(value)

            values.append(value)

        ws.append(values)

    # -----------------------------------------------------
    # Excel 서식
    # -----------------------------------------------------

    ws.freeze_panes = "A2"

    ws.auto_filter.ref = ws.dimensions

    for col in ws.columns:

        letter = col[0].column_letter

        ws.column_dimensions[letter].width = min(
            max(
                14,
                max(
                    len(str(cell.value or ""))
                    for cell in col
                ) + 2
            ),
            45
        )

    for row in ws.iter_rows(min_row=2):

        for cell in row:

            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

    # -----------------------------------------------------
    # 파일 생성 및 다운로드
    # -----------------------------------------------------

    output = BytesIO()

    wb.save(output)

    output.seek(0)

    return send_file(
        output,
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

    return {
        "status": "ok"
    }, 200


# =========================================================
# DB 초기화 및 서버 실행
# =========================================================

init_db()


if __name__ == "__main__":

    from waitress import serve

    serve(
        app,
        host="0.0.0.0",
        port=int(
            os.environ.get("PORT", "5000")
        )
    )
