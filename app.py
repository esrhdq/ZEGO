from dotenv import load_dotenv
load_dotenv()  # .env 파일이 있으면 자동 로드 (로컬 개발용, 없어도 무시)

from flask import Flask, render_template, request, redirect, url_for, session, jsonify, flash, send_file, g
from i18n import make_T, SUPPORTED, LANG_LABELS
import psycopg2
import psycopg2.extras
import psycopg2.pool
import os
import hashlib
import sqlite3
import re
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from functools import wraps
from io import BytesIO
from datetime import datetime, timezone, timedelta
from werkzeug.security import generate_password_hash, check_password_hash
import time as _time
# openpyxl은 다운로드 함수 내에서 지연 import (cold start 150ms 절감)

app = Flask(__name__, template_folder=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates'))

# ── 지점 이메일 시드 (branch code → email) ────────────────────────────────────
# 이미지에서 읽은 지점별 담당자 이메일. init_db에서 email이 비어있는 지점에만 적용.
_BRANCH_EMAIL_SEEDS = {
    'GMP': 'zegmp@eastarjet.com',        # 김포
    'CJU': 'zecju@eastarjet.com',        # 제주
    'CJJ': 'zecjj@eastarjet.com',        # 청주
    'KUV': 'zekuv@eastarjet.com',        # 군산
    'PUS': 'zepus@eastarjet.com',        # 부산/울산
    'ICN': 'zeicn@eastarjet.com',        # 인천
    'NRT': 'zenrt@eastarjet.com',        # 나리타(도쿄)
    'KIX': 'zekix@eastarjet.com',        # 간사이(오사카)
    'FUK': 'zefuk@eastarjet.com',        # 후쿠오카
    'TSA': 'zetsa@eastarjet.com',        # 송산(타이베이)
    'TPE': 'zetpe@eastarjet.com',        # 타오위안
    'BKK': 'zebkk@eastarjet.com',        # 방콕
    'DAD': 'zedadd2@eastarjet.com',      # 다낭
    'CXR': 'zecxr@eastarjet.com',        # 나트랑
    'PVG': 'zepvg@eastarjet.com',        # 상하이
    'PQC': 'zepqc@eastarjet.com',        # 푸꾸옥(무우쿡)
    'CNX': 'zecnx@eastarjet.com',        # 치앙마이
    'CTS': 'zects@eastarjet.com',        # 삿포로(지토세)
    'OKA': 'zeoka@eastarjet.com',        # 오키나와
    'KMJ': 'zekmi@eastarjet.com',        # 구마모토
    'YNJ': 'ls1012cv@eastarjet.com',     # 연길
    'CGO': 'rjl@eastarjet.com',          # 정저우
    'YNT': 'zeynt@eastarjet.com',        # 옌타이
    'MDC': 'zemdc@eastarjet.com',        # 마나도
    'TKS': 'zekcj@eastarjet.com',        # 도쿠시마
    'HKG': 'lsn.kim@eastarjet.com',      # 홍콩
    'ALA': 'zeala@eastarjet.com',        # 알마티
}

# ── 카탈로그 기본 카테고리 순서 ───────────────────────────────────────────────
CAT_ORDER = ['X-Banner', '저울', '스탠션', '아크릴 거치대', 'DESK TOP', '안내문', '카운터 종합 안내문', '간판·표찰', '스탬프·쿠폰', '기타']

# ── 운송아이템 카탈로그 기본 항목 (DB 시딩용) ─────────────────────────────────
CATALOG_ITEMS = [
    # X-Banner (15종)
    {'code':'xb01','img':'img_28','name':'승객 수하물 수취대 안내',         'cat':'X-Banner', 'sub_desc':'Baggage Claim Area<br>내용 추가 / 로고 변경',             'sort':10},
    {'code':'xb02','img':'img_31','name':'유모차 수취 안내',                 'cat':'X-Banner', 'sub_desc':'Baby Stroller Pick-up<br>로고 변경하여 진행',              'sort':20},
    {'code':'xb03','img':'img_25','name':'지연·결항·탑승구 변경 안내',       'cat':'X-Banner', 'sub_desc':'600×1800mm<br>중국어 / 대만어 / 일본어 3종',               'sort':30},
    {'code':'xb04','img':'img_21','name':'탑승수속 카운터',                  'cat':'X-Banner', 'sub_desc':'Check In Counter<br>チェックインカウンター / 办理手续柜台',   'sort':40},
    {'code':'xb05','img':'img_20','name':'탑승구',                           'cat':'X-Banner', 'sub_desc':'Boarding Gate',                                            'sort':50},
    {'code':'xb06','img':'img_07','name':'여권/탑승권 제시 안내',            'cat':'X-Banner', 'sub_desc':'600×1800mm / 2가지 시안<br>한·영·일·중 4개 언어',           'sort':60},
    {'code':'xb07','img':'img_44','name':'위탁수하물 금지물품 안내',         'cat':'X-Banner', 'sub_desc':'라이터 / 전자담배 / 배터리<br>3가지 시안',                   'sort':70},
    {'code':'xb12','img':'img_45','name':'위탁수하물 금지물품 안내 (대만)',  'cat':'X-Banner', 'sub_desc':'易斯達航空 / 대만 노선 전용<br>번체 중국어',                  'sort':80},
    {'code':'xb08','img':'img_12','name':'창문 닫이 안내 (군사공항용)',      'cat':'X-Banner', 'sub_desc':'연길 공항 전용<br>중국어(간/번체) 2종',                       'sort':90},
    {'code':'xb09','img':'img_36','name':'베트남용 ATC 안내',                'cat':'X-Banner', 'sub_desc':'지연 ATC 관련 안내문<br>베트남 노선 전용',                    'sort':100},
    {'code':'xb10','img':'img_34','name':'노선 안내',                        'cat':'X-Banner', 'sub_desc':'예) 인천 ↕ 팔라완<br>로고 변경하여 진행',                    'sort':110},
    {'code':'xb11','img':'img_39','name':'탑승 수속 안내 (운영시간)',        'cat':'X-Banner', 'sub_desc':'ZE[ ] COUNTER / 카운터 운영시간<br>チェックイン(Check-In)',   'sort':120},
    {'code':'sc01','img':'img_13','name':'기내 반입 수하물 안내 (저울 버전)','cat':'X-Banner', 'sub_desc':'55×40×20cm / 10kg<br>저울 버전 2개 + 저울 2개',              'sort':130},
    {'code':'rb03','img':'img_47','name':'INFORMATION',                      'cat':'X-Banner', 'sub_desc':'운영시간 안내 (한·중 2개 언어)',                              'sort':140},
    {'code':'rb04','img':'img_48','name':'국제선 대형수하물 위탁 카운터',    'cat':'X-Banner', 'sub_desc':'골프채 등 대형수하물 / 방향 표시',                            'sort':150},
    # 저울 (1종)
    {'code':'sc02','img':'img_38','name':'테스트 유닛',                      'cat':'저울',     'sub_desc':'기내반입 수하물 규격 확인용<br>내부 눈금(자) 포함',             'sort':10},
    # 스탠션 사인 꽂이 (4종)
    {'code':'st01','img':'img_02','name':'고정형 — 입구/출구 안내',          'cat':'스탠션',   'sub_desc':'300×300mm / 입구·출구·기다리는 곳',                           'sort':10},
    {'code':'st02','img':'img_29','name':'고정형 — 위탁수하물 금지물품',     'cat':'스탠션',   'sub_desc':'배터리 / 라이터 금지',                                         'sort':20},
    {'code':'st03','img':'img_04','name':'고정형 — 셀프체크인 승객 구분',   'cat':'스탠션',   'sub_desc':'CHECK-IN / BAG DROP / 2종 세트',                              'sort':30},
    {'code':'st04','img':'img_32','name':'고정형 — 셀프체크인 수하물 전용', 'cat':'스탠션',   'sub_desc':'KIOSK Baggage Check-in Counter',                              'sort':40},
    # 아크릴 거치대 (2종)
    {'code':'ac01','img':'img_01','name':'아크릴 거치대 (A4사이즈)',         'cat':'아크릴 거치대','sub_desc':'카운터용 A4 안내문 거치대',                              'sort':10},
    {'code':'ac02','img':'img_43','name':'약관 거치대 아크릴',               'cat':'아크릴 거치대','sub_desc':'290×320mm',                                             'sort':20},
    # DESK TOP SIGN (1종)
    {'code':'ds01','img':'img_46','name':'카운터 이석 및 수속마감 안내',     'cat':'DESK TOP', 'sub_desc':'360×170mm / 재질변경<br>한·영·일·중 4개 언어',               'sort':10},
    # 안내문 (2종)
    {'code':'nt01','img':'img_23','name':'탑승순서 안내문',                  'cat':'안내문',            'sub_desc':'580×1040mm<br>1~4단계 우선순서 표기',               'sort':10},
    {'code':'nt02','img':'img_11','name':'카운터 종합 안내문',               'cat':'안내문',            'sub_desc':'안내 내용 변경 가능<br>카운터 사이즈 확인 필요',      'sort':20},
    # 카운터 종합 안내문 (구 ROW BRD, 2종)
    {'code':'rb01','img':'img_05','name':'탑승순서 안내 (양면)',             'cat':'카운터 종합 안내문', 'sub_desc':'우선탑승 / BOARDING ZONE<br>사이즈·언어변경 가능', 'sort':10},
    {'code':'rb02','img':'img_06','name':'탑승중 안내',                      'cat':'카운터 종합 안내문', 'sub_desc':'NOW BOARDING',                                      'sort':20},
    # 간판·표찰 (3종)
    {'code':'sg01','img':'img_03','name':'사무실 간판 (부착형)',              'cat':'간판·표찰','sub_desc':'이스타항공 / イースタ-航空 / 易斯达航空公司<br>언어변경 가능', 'sort':10},
    {'code':'sg02','img':'img_42','name':'항공기피해 구제접수처 — 카운터형', 'cat':'간판·표찰','sub_desc':'200×155mm',                                                  'sort':20},
    {'code':'sg03','img':'img_17','name':'항공기피해 구제접수처 — 벽면부착형','cat':'간판·표찰','sub_desc':'190×100mm',                                                 'sort':30},
    # 스탬프·쿠폰 (4종)
    {'code':'sp01','img':'img_10','name':'GD 날인 스탬프 (중국노선)',        'cat':'스탬프·쿠폰','sub_desc':'지점명 변경하여 제작',                                    'sort':10},
    {'code':'sp02','img':'img_24','name':'AOC 도장 (인천)',                  'cat':'스탬프·쿠폰','sub_desc':'20mm 원형 / CORRECTION / AOC',                             'sort':20},
    {'code':'sp03','img':'img_27','name':'밀쿠폰 (Meal Coupon)',             'cat':'스탬프·쿠폰','sub_desc':'10,000원 / 사이즈·금액 변경 가능',                         'sort':30},
    {'code':'sp04','img':'img_26','name':'밀쿠폰 날짜 스탬프',               'cat':'스탬프·쿠폰','sub_desc':'38mm / EASTAR JET 로고 포함<br>날짜변경 가능',             'sort':40},
]
_secret = os.environ.get('SECRET_KEY', '')
if not _secret:
    import warnings
    warnings.warn('[SECURITY] SECRET_KEY 환경변수가 설정되지 않았습니다. 프로덕션에서는 반드시 설정하세요.')
    _secret = 'dev-secret-key-change-in-production'
app.secret_key = _secret
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(minutes=30)

DATABASE_URL = os.environ.get('DATABASE_URL', '')

# ── 메일 발송 설정 ────────────────────────────────────────────────────────────
MAIL_HOST = os.environ.get('MAIL_HOST', '')
MAIL_PORT = int(os.environ.get('MAIL_PORT', '587'))
MAIL_USER = os.environ.get('MAIL_USER', '')
MAIL_PASS = os.environ.get('MAIL_PASS', '')
MAIL_FROM = os.environ.get('MAIL_FROM', MAIL_USER)
# URL → 키워드 인자 dict 변환 (psycopg2.connect(**_PG)로 사용)
# URL 파싱 대신 키워드 인자를 쓰면 비밀번호 특수문자([, ], @ 등) 인코딩 불필요
_PG = {}
if DATABASE_URL:
    try:
        # 1차 시도: urlparse (Python < 3.12 또는 안전한 비밀번호)
        from urllib.parse import urlparse, unquote
        _p = urlparse(DATABASE_URL)
        _PG = {
            'host':    _p.hostname,
            'port':    _p.port or 5432,
            'user':    _p.username,
            'password': unquote(_p.password) if _p.password else '',
            'dbname':  (_p.path or '/postgres').lstrip('/') or 'postgres',
            'sslmode': 'require',
            'connect_timeout': 5,
            'keepalives': 1,
            'keepalives_idle': 10,
            'keepalives_interval': 5,
            'keepalives_count': 3,
        }
    except Exception:
        # 2차 시도: 수동 파싱 — Python 3.12에서 [ 포함 비밀번호 URL 파싱 실패 시
        # rfind('@')로 userinfo/host 경계를 찾고 raw 비밀번호를 그대로 사용
        try:
            _pi   = DATABASE_URL.index('://')
            _rest = DATABASE_URL[_pi + 3:]          # user:pass@host:port/db
            _sl   = _rest.find('/')
            _netloc = _rest[:_sl] if _sl >= 0 else _rest
            _path   = _rest[_sl + 1:] if _sl >= 0 else 'postgres'
            _at   = _netloc.rfind('@')
            _userinfo = _netloc[:_at]
            _hostport = _netloc[_at + 1:]
            _ci   = _userinfo.index(':')
            _user = _userinfo[:_ci]
            _pw   = _userinfo[_ci + 1:]             # raw 비밀번호 — 인코딩 불필요
            _hp   = _hostport.rsplit(':', 1)
            _PG = {
                'host':    _hp[0],
                'port':    int(_hp[1]) if len(_hp) > 1 else 5432,
                'user':    _user,
                'password': _pw,
                'dbname':  _path.split('?')[0] or 'postgres',
                'sslmode': 'require',
                'connect_timeout': 10,
                'keepalives': 1,
                'keepalives_idle': 10,
                'keepalives_interval': 5,
                'keepalives_count': 3,
            }
        except Exception:
            _PG = {}


ALLOWED_IPS  = [ip.strip() for ip in os.environ.get('ALLOWED_IPS', '').split(',') if ip.strip()]
USE_SQLITE   = not _PG
_catalog_table_ready   = False  # warm 인스턴스에서 DDL 재실행 방지
_user_deleted_migrated = False  # user_deleted 컬럼 마이그레이션 완료 여부
_img_tmp_warmed        = False  # 이미지 /tmp 일괄 캐시 완료 여부
_DB_INITIALIZED        = False  # cold start당 init_db 1회만 실행
_PG_POOL               = None   # psycopg2 ThreadedConnectionPool (PG 전용)
# ── 성능 캐시 설정 ────────────────────────────────────────────────────────────
_NOTIF_TTL           = 30   # 알림 카운트 세션 캐시 TTL (초) — 매 요청 DB 조회 방지
# Vercel 환경에서는 /tmp만 쓰기 가능 — 로컬은 프로젝트 폴더 사용
_local_db    = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'inventory.db')
SQLITE_DB    = '/tmp/inventory.db' if not os.access(os.path.dirname(_local_db), os.W_OK) else _local_db


# ── DB 연결 ───────────────────────────────────────────────────────────────────

class _DB:
    """psycopg2를 sqlite3 인터페이스처럼 사용하기 위한 래퍼"""
    def __init__(self, conn, pool=None):
        self._conn = conn
        self._pool = pool       # ThreadedConnectionPool 참조 (있으면 putconn으로 반환)
        self._returned = False  # 이중 반환 방지

    def execute(self, sql, params=()):
        cur = self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
        cur.execute(sql, params if params else None)
        return cur

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        if self._returned:
            return
        self._returned = True
        if self._pool and not self._conn.closed:
            try:
                self._pool.putconn(self._conn)
            except Exception:
                try:
                    self._conn.close()
                except Exception:
                    pass
        elif not self._conn.closed:
            try:
                self._conn.close()
            except Exception:
                pass


def _pg_to_sqlite(sql):
    """PostgreSQL SQL을 SQLite 호환 구문으로 변환"""
    # TO_CHAR 변환 (INTERVAL 포함 케이스 먼저)
    sql = re.sub(
        r"TO_CHAR\(CURRENT_DATE\s*-\s*INTERVAL\s*'(\d+)\s*months',\s*'YYYY-MM'\)",
        r"strftime('%Y-%m', date('now', '-\1 months'))", sql)
    sql = re.sub(r"TO_CHAR\(CURRENT_DATE,\s*'YYYY-MM'\)", "strftime('%Y-%m', 'now')", sql)
    sql = re.sub(r"TO_CHAR\(([^,]+),\s*'YYYY-MM'\)", r"strftime('%Y-%m', \1)", sql)
    # INTERVAL 날짜 산술
    sql = re.sub(r"CURRENT_DATE\s*-\s*INTERVAL\s*'(\d+)\s*months'", r"date('now', '-\1 months')", sql)
    sql = re.sub(r"CURRENT_DATE\s*-\s*INTERVAL\s*'(\d+)\s*days'", r"date('now', '-\1 days')", sql)
    # 타입 캐스트
    sql = re.sub(r'(\w+(?:\.\w+)*)::date\b', r'date(\1)', sql)
    sql = re.sub(r'(\w+(?:\.\w+)*)::text\b', r'\1', sql)
    # NOW() → CURRENT_TIMESTAMP
    sql = re.sub(r'\bNOW\(\)', 'CURRENT_TIMESTAMP', sql, flags=re.IGNORECASE)
    # 플레이스홀더
    sql = sql.replace('%s', '?')
    return sql


class _SQLiteDB:
    def __init__(self, conn):
        self._conn = conn

    def execute(self, sql, params=()):
        sql = _pg_to_sqlite(sql)
        cur = self._conn.cursor()
        cur.execute(sql, list(params) if params else [])
        return cur

    def commit(self):   self._conn.commit()
    def rollback(self): self._conn.rollback()
    def close(self):    self._conn.close()


def _get_pg_pool():
    """모듈 단위 ThreadedConnectionPool 재사용은 비활성화.
    Vercel처럼 인스턴스가 여러 개 동시에 뜨는 서버리스 환경에서는 각 인스턴스가
    풀 커넥션을 계속 붙잡고 있어 Supabase 세션 풀러의 최대 클라이언트 수
    (EMAXCONNSESSION)를 넘기는 원인이 됐음 — 요청마다 새로 연결하고 요청이
    끝나면 바로 닫는 방식으로 되돌림(_acquire_pg_db 참고).
    """
    return None


class _RequestScopedDB:
    """g.db에 저장되는 래퍼 — 요청 처리 중 라우트가 부르는 close()는 no-op으로
    무시하고, 실제 커넥션 종료는 teardown_appcontext에서 한 번만 수행한다.
    (라우트가 render_template 전에 conn.close()를 부르면, 알림 배지를 채우는
    컨텍스트 프로세서가 뒤늦게 DB에 접근할 때 매번 새 커넥션을 여는 문제가 있었음 —
    페이지 하나당 커넥션 핸드셰이크가 2회 이상 발생해 로딩이 느려지는 주 원인이었음)"""
    def __init__(self, real_db):
        self._real = real_db

    def execute(self, sql, params=()):
        return self._real.execute(sql, params)

    def commit(self):
        self._real.commit()

    def rollback(self):
        self._real.rollback()

    def close(self):
        pass

    def _teardown_close(self):
        self._real.close()

    @property
    def _returned(self):
        return getattr(self._real, '_returned', False)

    @property
    def _conn(self):
        return getattr(self._real, '_conn', None)


def _acquire_pg_db():
    """커넥션 풀에서 재사용 우선 시도(warm 인스턴스에서 매 요청 새 핸드셰이크를
    피함) — 풀이 없거나 풀 커넥션이 죽어있으면 직접 연결 + 재시도로 폴백
    (연결 한도 초과 시 최대 10초 대기)."""
    import random
    pool = None
    try:
        pool = _get_pg_pool()
    except Exception as e:
        print(f'[_acquire_pg_db] pool init 실패: {e}')
    if pool:
        conn = None
        try:
            conn = pool.getconn()
            with conn.cursor() as _cur:
                _cur.execute('SELECT 1')
            conn.rollback()
            return _DB(conn, pool=pool)
        except Exception as e:
            print(f'[_acquire_pg_db] 풀 커넥션 불량, 폐기 후 직접 연결로 폴백: {e}')
            if conn is not None:
                try:
                    pool.putconn(conn, close=True)
                except Exception:
                    pass

    last_err = None
    for wait in (0, 1, 2, 4):
        conn = None
        try:
            if wait:
                _time.sleep(wait + random.uniform(0, 0.5))
            conn = psycopg2.connect(**_PG)
            with conn.cursor() as _cur:
                _cur.execute('SELECT 1')
            conn.rollback()
            return _DB(conn)
        except Exception as e:
            last_err = e
            if conn:
                try: conn.close()
                except Exception: pass
    raise last_err


def get_db():
    if 'db' not in g:
        if USE_SQLITE:
            conn = sqlite3.connect(SQLITE_DB)
            conn.row_factory = sqlite3.Row
            g.db = _RequestScopedDB(_SQLiteDB(conn))
        else:
            g.db = _RequestScopedDB(_acquire_pg_db())
    else:
        db = g.db
        # 연결이 죽은 경우(네트워크 문제 등)에만 새 연결 획득 —
        # 라우트가 부른 close()는 이제 no-op이라 _returned는 항상 False
        if not USE_SQLITE and (
            getattr(db, '_returned', False) or
            (hasattr(db, '_conn') and db._conn and db._conn.closed)
        ):
            g.db = _RequestScopedDB(_acquire_pg_db())
    return g.db

@app.teardown_appcontext
def close_db(e=None):
    db = g.pop('db', None)
    if db is not None:
        try:
            db._teardown_close()
        except Exception:
            pass


def hash_pw(pw):
    return generate_password_hash(pw, method='pbkdf2:sha256:600000')


_MAIL_FOOTER_TXT = (
    '\n\n※ 본 메일은 발신전용입니다. '
    '문의사항은 해당 담당자에게 직접 연락하여 주시기 바랍니다.'
)
_MAIL_FOOTER_HTML = (
    '<p style="margin-top:20px;font-size:12px;color:#cc1625;">'
    '※ 본 메일은 발신전용입니다. '
    '문의사항은 해당 담당자에게 직접 연락하여 주시기 바랍니다.</p>'
)

def send_mail(to_list, subject, body):
    """to_list: 이메일 주소 리스트. MAIL_HOST 미설정 시 무시. 성공 여부(bool) 반환."""
    if not MAIL_HOST or not MAIL_USER or not to_list:
        return False
    recipients = [addr for addr in to_list if addr and addr.strip()]
    if not recipients:
        return False
    try:
        msg = MIMEMultipart('alternative')
        msg['Subject'] = subject
        msg['From']    = MAIL_FROM
        msg['To']      = ', '.join(recipients)
        msg.attach(MIMEText(_MAIL_FOOTER_TXT.strip() + '\n\n' + body, 'plain', 'utf-8'))
        body_html = _MAIL_FOOTER_HTML + '<div style="font-family:sans-serif;font-size:14px;white-space:pre-wrap">' + body.replace('\n', '<br>') + '</div>'
        msg.attach(MIMEText(body_html, 'html', 'utf-8'))
        if MAIL_PORT == 465:
            with smtplib.SMTP_SSL(MAIL_HOST, MAIL_PORT, timeout=10) as server:
                server.login(MAIL_USER, MAIL_PASS)
                server.sendmail(MAIL_FROM, recipients, msg.as_string())
        else:
            with smtplib.SMTP(MAIL_HOST, MAIL_PORT, timeout=10) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(MAIL_USER, MAIL_PASS)
                server.sendmail(MAIL_FROM, recipients, msg.as_string())
        return True
    except Exception as e:
        app.logger.warning(f'[send_mail] 발송 실패: {e}')
        return False


def verify_pw(pw, stored):
    if stored.startswith('pbkdf2:') or stored.startswith('scrypt:'):
        return check_password_hash(stored, pw)
    # 레거시 SHA256 (솔트 없음) — 검증 후 자동 재해시 처리됨
    return hashlib.sha256(pw.encode()).hexdigest() == stored


def _get_T():
    """현재 세션 언어로 T() 함수 반환."""
    return make_T(session.get('lang', 'ko'))


def pw_shares_old(pw, old_pw, n=4):
    """새 비밀번호에 기존 비밀번호의 연속 n글자 이상이 그대로 들어 있으면 True (대소문자 무시)."""
    pw, old = (pw or '').lower(), (old_pw or '').lower()
    return any(old[i:i + n] in pw for i in range(len(old) - n + 1))


def validate_password(pw, T=None, old_pw=None):
    if T is None:
        T = make_T(session.get('lang', 'ko') if session else 'ko')
    if len(pw) < 8:
        return T('pw.validate_length')
    if old_pw and pw_shares_old(pw, old_pw):
        return T('pw.validate_same_old')
    kinds = sum([
        bool(re.search(r'[A-Z]', pw)),
        bool(re.search(r'[a-z]', pw)),
        bool(re.search(r'[0-9]', pw)),
        bool(re.search(r'[^A-Za-z0-9]', pw)),
    ])
    if kinds < 3:
        return T('pw.validate_complexity')
    return None


def _to_dt(val):
    """str/datetime 모두 timezone-aware datetime으로 변환. 실패 시 None 반환."""
    if val is None:
        return None
    if isinstance(val, str):
        try:
            val = datetime.fromisoformat(val.replace(' ', 'T'))
        except Exception:
            return None
    if hasattr(val, 'tzinfo') and val.tzinfo is None:
        val = val.replace(tzinfo=timezone.utc)
    return val


def _wants_json():
    """fetch()로 보낸 JSON API 호출인지 판별 (세션 만료 시 HTML 리다이렉트 대신 401 JSON 응답용)."""
    return request.is_json or request.path.startswith('/api/')


def _session_expired_response():
    return jsonify({'ok': False, 'session_expired': True, 'msg': _get_T()('flash.session_expired')}), 401


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            if _wants_json():
                return _session_expired_response()
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated


def _client_ip():
    forwarded = request.headers.get('X-Forwarded-For', '')
    return forwarded.split(',')[0].strip() if forwarded else (request.remote_addr or '')


def log_action(action, target_info=''):
    try:
        conn = get_db()
        conn.execute(
            'INSERT INTO access_logs (user_id, username, action, target_info, ip_address, created_at) '
            'VALUES (%s, %s, %s, %s, %s, NOW())',
            (session.get('user_id'), session.get('username'), action, target_info, _client_ip())
        )
        conn.commit()
        conn.close()
    except Exception:
        pass


# ── 이메일 전송 헬퍼 ──────────────────────────────────────────────────────────

def send_email(to_addr, subject, body_html):
    """환경변수: SMTP_HOST, SMTP_PORT(기본587), SMTP_USER, SMTP_PASS, SMTP_FROM"""
    smtp_host = os.environ.get('SMTP_HOST', '')
    smtp_user = os.environ.get('SMTP_USER', '')
    if not smtp_host or not smtp_user:
        app.logger.warning(f'SMTP 미설정, 메일 전송 생략: to={to_addr}')
        return False
    try:
        smtp_port = int(os.environ.get('SMTP_PORT', '587'))
        smtp_pass = os.environ.get('SMTP_PASS', '')
        smtp_from = os.environ.get('SMTP_FROM', smtp_user)
        msg = MIMEMultipart('alternative')
        msg['Subject'] = subject
        msg['From']    = smtp_from
        msg['To']      = to_addr
        msg.attach(MIMEText(body_html, 'html', 'utf-8'))
        with smtplib.SMTP(smtp_host, smtp_port, timeout=10) as srv:
            srv.ehlo(); srv.starttls(); srv.login(smtp_user, smtp_pass)
            srv.sendmail(smtp_from, [to_addr], msg.as_string())
        return True
    except Exception as e:
        app.logger.error(f'메일 전송 실패 ({to_addr}): {e}')
        return False


# ── 운송양식 신청 기간 헬퍼 ────────────────────────────────────────────────

def _branch_eligible_for_period(period_row, branch_id):
    """해당 지점이 이 신청 기간의 대상인지 확인.
    eligible_branch_ids가 비어있으면 전체 지점 허용. branch_id가 None(관리자 등)이면 항상 허용."""
    if not period_row or branch_id is None:
        return True
    raw = (dict(period_row).get('eligible_branch_ids') or '').strip()
    if not raw:
        return True
    ids = {s.strip() for s in raw.split(',') if s.strip()}
    return str(branch_id) in ids


def _get_active_supply_period(branch_id=None):
    """현재 활성화된 신청 기간 반환. branch_id가 신청가능지점에 없으면 None."""
    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'
    today = datetime.now(_KST).strftime('%Y-%m-%d')
    row = conn.execute(
        f"SELECT * FROM form_supply_settings WHERE is_enabled=1 AND period_start<={ph} AND period_end>={ph} ORDER BY id DESC LIMIT 1",
        (today, today)
    ).fetchone()
    if row and not _branch_eligible_for_period(row, branch_id):
        return None
    return row


def _get_active_catalog_period(branch_id=None):
    """운송아이템 신청 활성 기간 반환. branch_id가 신청가능지점에 없으면 None."""
    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'
    today = datetime.now(_KST).strftime('%Y-%m-%d')
    try:
        row = conn.execute(
            f"SELECT * FROM catalog_settings WHERE is_enabled=1 AND period_start<={ph} AND period_end>={ph} ORDER BY id DESC LIMIT 1",
            (today, today)
        ).fetchone()
        if row and not _branch_eligible_for_period(row, branch_id):
            return None
        return row
    except Exception:
        return None


def _build_catalog_period_ctx(branch_id=None):
    """catalog_settings 최신 행 + in_range/eligible 플래그를 dict로 반환."""
    conn = get_db()
    today = datetime.now(_KST).strftime('%Y-%m-%d')
    try:
        latest = conn.execute('SELECT * FROM catalog_settings ORDER BY id DESC LIMIT 1').fetchone()
    except Exception:
        latest = None
    if not latest:
        return None
    d = dict(latest)
    d['in_range'] = str(d.get('period_start', '')) <= today <= str(d.get('period_end', ''))
    d['eligible'] = _branch_eligible_for_period(d, branch_id)
    return d


# ── Jinja2 필터 ──────────────────────────────────────────────────────────────

_KST = timezone(timedelta(hours=9))

@app.template_filter('dt')
def dt_filter(value, fmt='%Y-%m-%d %H:%M'):
    if value is None:
        return '—'
    try:
        if isinstance(value, str):
            dt = datetime.fromisoformat(value.replace(' ', 'T'))
        elif isinstance(value, datetime):
            dt = value
        else:
            return str(value)[:16]
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(_KST).strftime(fmt)
    except Exception:
        return str(value)[:16]


_UNIT_KO_EN = [
    ('포대', 'bag'), ('묶음', 'bundle'), ('봉투', 'envelope'),
    ('장', ' sheets'), ('개', ' pcs'), ('동', ' bundles'),
    ('등', ' units'), ('조', ' sets'), ('봉', ' packs'),
    ('통', ' rolls'), ('매', ' sheets'), ('부', ' copies'),
    ('권', 'booklet'),
]

@app.template_filter('unit_i18n')
def unit_i18n_filter(unit_str):
    import re as _re
    if not unit_str:
        return unit_str
    lang = session.get('lang', 'ko')
    if lang == 'ko':
        return unit_str
    result = unit_str
    for ko, en in _UNIT_KO_EN:
        result = result.replace(ko, en)
    return _re.sub(r'  +', ' ', result).strip()


# ── 오류 핸들러 (디버그용) ────────────────────────────────────────────────────

@app.errorhandler(Exception)
def handle_exception(e):
    import traceback
    tb = traceback.format_exc()
    print(f"[UNHANDLED ERROR] {tb}")
    is_conn_error = 'max clients reached' in str(e) or 'EMAXCONNSESSION' in str(e) or 'connection' in str(e).lower()
    # AJAX(JSON) 요청은 HTML 페이지를 반환하면 res.json() 파싱이 깨져 버튼이
    # "Unexpected token '<'" 오류로 조용히 실패하므로, 항상 JSON으로 응답한다.
    if _wants_json():
        T = _get_T()
        if is_conn_error:
            return jsonify({'ok': False, 'msg': T('flash.server_busy')}), 503
        return jsonify({'ok': False, 'msg': T('flash.processing_error')}), 500
    # DB 연결 한도 초과 시 친절한 메시지
    if is_conn_error:
        return '''<!doctype html><html lang="ko"><head><meta charset="utf-8">
<title>잠시 후 다시 시도해주세요</title>
<style>body{font-family:sans-serif;display:flex;align-items:center;justify-content:center;height:100vh;margin:0;background:#fff8f8}
.box{text-align:center;padding:40px;border-radius:16px;border:1px solid #fca5a5;background:#fff}
h2{color:#b91c1c;margin-bottom:8px}p{color:#555;margin:4px 0}.spinner{font-size:2rem;margin-bottom:16px}
#cnt{font-weight:700;color:#b91c1c}</style>
</head><body><div class="box">
<div class="spinner">⏳</div>
<h2>서버가 잠시 혼잡합니다</h2>
<p>DB 연결이 일시적으로 초과되었습니다.</p>
<p><span id="cnt">5</span>초 후 자동으로 이전 페이지로 돌아갑니다.</p>
<p style="margin-top:16px"><a href="#" onclick="history.back();return false;" style="color:#b91c1c">지금 돌아가기</a></p>
</div>
<script>var n=5;var t=setInterval(function(){n--;document.getElementById('cnt').textContent=n;if(n<=0){clearInterval(t);history.back();}},1000);</script>
</body></html>''', 503
    return f"<pre style='color:red'>{tb}</pre>", 500


# ── 템플릿 전역 컨텍스트 ────────────────────────────────────────────────────────

def _transfer_pending_notifs(conn, from_branch_id=None):
    """대기 중인 지점 간 이전 신청을 알림 항목(message/created_at) 형태로 조회."""
    if from_branch_id is not None:
        rows = conn.execute(
            'SELECT tr.id, b1.name AS from_name, b2.name AS to_name, tr.created_at '
            'FROM transfer_requests tr '
            'JOIN branches b1 ON b1.id = tr.from_branch_id '
            'JOIN branches b2 ON b2.id = tr.to_branch_id '
            "WHERE tr.from_branch_id=%s AND tr.status='PENDING' "
            'ORDER BY tr.id DESC LIMIT 10',
            (from_branch_id,)
        ).fetchall()
    else:
        rows = conn.execute(
            'SELECT tr.id, b1.name AS from_name, b2.name AS to_name, tr.created_at '
            'FROM transfer_requests tr '
            'JOIN branches b1 ON b1.id = tr.from_branch_id '
            'JOIN branches b2 ON b2.id = tr.to_branch_id '
            "WHERE tr.status='PENDING' "
            'ORDER BY tr.id DESC LIMIT 10'
        ).fetchall()
    return [
        {'message': f"[지점 간 이전 승인 대기] {r['from_name']} → {r['to_name']} — 신청 #{r['id']}",
         'created_at': r['created_at']}
        for r in rows
    ]


def _merge_notifs(*lists, limit=10):
    combined = []
    for lst in lists:
        combined.extend(lst)
    try:
        combined.sort(key=lambda n: n['created_at'], reverse=True)
    except TypeError:
        pass
    return combined[:limit]


def _fetch_admin_pending_notifs(conn):
    """관리자용 대기 알림(이관/운송양식/운송아이템) 카운트 + 최신 목록을 조회."""
    tr_row = conn.execute(
        "SELECT COUNT(*) AS cnt FROM transfer_requests WHERE status='PENDING'"
    ).fetchone()
    notif_transfer = int(tr_row['cnt']) if tr_row else 0
    transfer_notifs = _transfer_pending_notifs(conn)

    fs_rows = conn.execute(
        'SELECT fsr.id, b.name AS branch_name, fsr.created_at '
        'FROM form_supply_requests fsr '
        'JOIN branches b ON b.id = fsr.branch_id '
        'WHERE fsr.status=%s '
        'ORDER BY fsr.id DESC LIMIT 10',
        ('pending',)
    ).fetchall()
    notif_form_supply = len(fs_rows)
    form_supply_notifs = [
        {'message': f"[운송양식 신청] {r['branch_name']} — 신청 #{r['id']}",
         'created_at': r['created_at']}
        for r in fs_rows
    ]

    notif_catalog = 0
    catalog_notifs = []
    try:
        cat_row = conn.execute(
            "SELECT COUNT(*) AS cnt FROM catalog_requests WHERE status='pending'"
        ).fetchone()
        notif_catalog = int(cat_row['cnt']) if cat_row else 0
        cat_rows = conn.execute(
            'SELECT cr.id, b.name AS branch_name, cr.created_at '
            'FROM catalog_requests cr '
            'JOIN branches b ON b.id = cr.branch_id '
            "WHERE cr.status='pending' "
            'ORDER BY cr.id DESC LIMIT 10'
        ).fetchall()
        catalog_notifs = [
            {'message': f"[운송아이템 신청] {r['branch_name']} — 신청 #{r['id']}",
             'created_at': r['created_at']}
            for r in cat_rows
        ]
    except Exception:
        pass

    notif_count = notif_transfer + notif_form_supply + notif_catalog
    notif_list = _merge_notifs(transfer_notifs, form_supply_notifs, catalog_notifs)
    return notif_count, notif_list, notif_transfer, notif_form_supply, notif_catalog


@app.context_processor
def inject_globals():
    notif_count       = 0
    notif_list        = []
    notif_pending_tr  = 0   # 이관 승인 대기 건수 (팝업용)
    notif_transfer    = 0   # 지점 간 이전 배지
    notif_form_supply = 0   # 운송양식 신청 관리 배지 (admin)
    notif_catalog     = 0   # 운송아이템 신청 배지 (admin)
    pw_expire_days    = None
    bid  = session.get('branch_id')
    role = session.get('role')

    if 'user_id' in session:
        changed_ts = session.get('_pwd_changed_at', 0)
        if changed_ts:
            elapsed = datetime.now(timezone.utc).timestamp() - changed_ts
            pw_expire_days = int(180 - elapsed / 86400)

        now_ts = datetime.now(timezone.utc).timestamp()
        if now_ts - session.get('_notif_ts', 0) < _NOTIF_TTL:
            notif_count       = session.get('_notif_count', 0)
            notif_pending_tr  = session.get('_notif_pending_tr', 0)
            notif_transfer    = session.get('_notif_transfer', 0)
            notif_form_supply = session.get('_notif_form_supply', 0)
            notif_catalog     = session.get('_notif_catalog', 0)
            # notif_list + unread count는 캐시하지 않고 항상 fresh하게 조회
            if role == 'admin':
                try:
                    _c = get_db()
                    notif_count, notif_list, notif_transfer, notif_form_supply, notif_catalog = \
                        _fetch_admin_pending_notifs(_c)
                    _c.close()
                except Exception:
                    pass
            elif bid:
                try:
                    _c = get_db()
                    real_notifs = _c.execute(
                        'SELECT id, message, created_at FROM notifications '
                        'WHERE branch_id=%s AND is_read=0 ORDER BY id DESC LIMIT 10',
                        (bid,)
                    ).fetchall()
                    transfer_notifs = _transfer_pending_notifs(_c, from_branch_id=bid)
                    notif_list = _merge_notifs(transfer_notifs, real_notifs)
                    _c.close()
                    # 배지 카운트도 실제 미읽은 수로 재계산 (캐시 불일치 방지)
                    notif_count = notif_pending_tr + len(real_notifs)
                except Exception:
                    pass
        else:
            try:
                conn = get_db()
                if role == 'admin':
                    notif_count, notif_list, notif_transfer, notif_form_supply, notif_catalog = \
                        _fetch_admin_pending_notifs(conn)

                elif bid:
                    r = conn.execute(
                        'SELECT '
                        '  (SELECT COUNT(*) FROM transfer_requests WHERE from_branch_id=%s AND status=%s) AS pending,'
                        '  (SELECT COUNT(*) FROM notifications WHERE branch_id=%s AND is_read=0) AS unread',
                        (bid, 'PENDING', bid)
                    ).fetchone()
                    notif_pending_tr = int(r['pending']) if r else 0
                    notif_transfer   = notif_pending_tr
                    notif_count      = (notif_pending_tr + int(r['unread'])) if r else 0
                    real_notifs      = conn.execute(
                        'SELECT id, message, created_at FROM notifications '
                        'WHERE branch_id=%s AND is_read=0 ORDER BY id DESC LIMIT 10',
                        (bid,)
                    ).fetchall()
                    transfer_notifs = _transfer_pending_notifs(conn, from_branch_id=bid)
                    notif_list = _merge_notifs(transfer_notifs, real_notifs)
                conn.close()
            except Exception:
                pass
            session['_notif_count']       = notif_count
            session['_notif_pending_tr']  = notif_pending_tr
            session['_notif_transfer']    = notif_transfer
            session['_notif_form_supply'] = notif_form_supply
            session['_notif_catalog']     = notif_catalog
            session['_notif_ts']          = now_ts

    return {'notif_count': notif_count, 'notif_list': notif_list,
            'notif_pending_tr': notif_pending_tr,
            'notif_transfer': notif_transfer,
            'notif_form_supply': notif_form_supply,
            'notif_catalog': notif_catalog,
            'endpoint': request.endpoint, 'pw_expire_days': pw_expire_days,
            'now_dt': datetime.now(_KST),
            'can_view_trs': _trs_can_view() if 'user_id' in session else False}


# ── IP 화이트리스트 + 세션 타임아웃 ─────────────────────────────────────────

@app.before_request
def ensure_db_ready():
    """init_db 실패 시 다음 요청에서 재시도 (Neon cold-start 대응)."""
    if request.path == '/ping':
        return  # ping은 DB 초기화 없이 즉시 응답
    if not _DB_INITIALIZED and not USE_SQLITE:
        try:
            init_db()
        except Exception as _e:
            print(f'[ensure_db_ready] {_e}')


@app.before_request
def check_ip_and_session():
    # IP 화이트리스트 (/ping은 Vercel Cron이 호출하므로 제외)
    if ALLOWED_IPS and request.path != '/ping':
        client_ip = _client_ip()
        if client_ip not in ALLOWED_IPS:
            return render_template('403.html'), 403

    # 초기 비밀번호 강제 변경 — admin 제외 (password_changed_at IS NULL → _pwd_changed_at=0)
    if 'user_id' in session and session.get('role') != 'admin' and \
            request.endpoint not in ('change_password', 'logout', 'set_lang', None):
        if not session.get('_pwd_changed_at'):
            if _wants_json():
                return _session_expired_response()
            flash(_get_T()('srv.change_init_pw'), 'warning')
            return redirect(url_for('change_password'))

    # 비밀번호 만료: 당일(<=0)만 강제 리디렉트, 7일 이하는 배너 경고만
    if 'user_id' in session and request.endpoint not in ('change_password', 'logout', 'set_lang', None):
        changed_ts = session.get('_pwd_changed_at', 0)
        if changed_ts:
            elapsed = datetime.now(timezone.utc).timestamp() - changed_ts
            days_left = int(180 - elapsed / 86400)
            if days_left <= 0:
                if _wants_json():
                    return _session_expired_response()
                _t = make_T(session.get('lang', 'ko'))
                flash(_t('chpw.pw_expired_flash'), 'danger')
                return redirect(url_for('change_password'))

    # 30분 유휴 세션 만료 (API 엔드포인트 제외)
    if 'user_id' in session and not request.path.startswith('/api/'):
        last = session.get('_last_activity', 0)
        now_ts = datetime.now(timezone.utc).timestamp()
        if now_ts - last > 1800:
            uid = session.get('user_id')
            uname = session.get('username')
            _lang = session.get('lang')
            session.clear()
            if _lang:
                session['lang'] = _lang   # 자동 로그아웃 후에도 쓰던 언어 유지
            try:
                conn = get_db()
                conn.execute(
                    'INSERT INTO access_logs (user_id, username, action, ip_address, created_at) '
                    'VALUES (%s, %s, %s, %s, NOW())',
                    (uid, uname, '세션만료_자동로그아웃', _client_ip())
                )
                conn.commit()
                conn.close()
            except Exception:
                pass
            if _wants_json():
                return _session_expired_response()
            flash(_get_T()('srv.idle_logout'), 'warning')
            return redirect(url_for('login'))
        session['_last_activity'] = now_ts
        session.permanent = True


# ── TRS(무전기) 테이블 — init_db()가 import 시점에 실행되므로 그보다 위에 정의 ──

TRS_DEPTS    = ['총괄', '여객조업사', '램프조업사', '기타']
TRS_DEPT_FIRST = ('총괄', '여객조업사', '램프조업사')   # 목록 노출 순서 고정: 이 셋이 항상 맨 앞


def _trs_sort_key(d):
    """무전기 목록 정렬: 총괄 > 여객조업사 > 램프조업사(비고 BSA 먼저) > 그 밖의 사용처(이름순) > 미지정,
    같은 묶음 안에서는 무전번호순."""
    dept = d.get('dept') or ''
    rank = TRS_DEPT_FIRST.index(dept) if dept in TRS_DEPT_FIRST else (len(TRS_DEPT_FIRST) if dept else 99)
    no = d.get('radio_no') or ''
    # 램프조업사 안에서는 비고에 BSA 가 적힌 무전기를 먼저
    sub = 0 if dept == '램프조업사' and 'BSA' in (d.get('memo') or '').upper() else 1
    return (rank, dept, sub, int(no) if no.isdigit() else 99999, no)


TRS_STATUSES = ['정상', '수리중', '고장', '분실', '예비', '반납']
TRS_MODELS   = ['Radger +10', 'Radger +20']
_TRS_FIELDS  = ('radio_no', 'model', 'activated_on', 'branch_id',
                'dept', 'holder', 'can_call', 'status', 'memo')
_TRS_LABELS  = {'radio_no': '무전번호', 'model': '단말기종',
                'activated_on': '개통일자', 'branch_id': '지점', 'dept': '사용처',
                'holder': '사용업체/담당', 'can_call': '통화가능',
                'status': '상태',
                'memo': '비고'}


def _ensure_trs_tables(conn, pg):
    """trs_radios / trs_history 생성 + 비어 있으면 관리대장(26.08.20) 데이터 시딩."""
    pk = 'SERIAL PRIMARY KEY' if pg else 'INTEGER PRIMARY KEY'
    bool_t = 'BOOLEAN NOT NULL DEFAULT FALSE' if pg else 'INTEGER NOT NULL DEFAULT 0'
    conn.execute(f'''
        CREATE TABLE IF NOT EXISTS trs_radios (
            id           {pk},
            radio_no     TEXT NOT NULL UNIQUE,
            model        TEXT NOT NULL DEFAULT '',
            activated_on TEXT NOT NULL DEFAULT '',
            branch_id    INTEGER,
            dept         TEXT NOT NULL DEFAULT '',
            holder       TEXT NOT NULL DEFAULT '',
            can_call     {bool_t},
            talk_groups  TEXT NOT NULL DEFAULT '',
            status       TEXT NOT NULL DEFAULT '정상',
            memo         TEXT NOT NULL DEFAULT '',
            updated_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_by   TEXT NOT NULL DEFAULT ''
        )
    ''')
    conn.execute(f'''
        CREATE TABLE IF NOT EXISTS trs_history (
            id         {pk},
            radio_id   INTEGER,
            radio_no   TEXT NOT NULL DEFAULT '',
            action     TEXT NOT NULL DEFAULT '',
            detail     TEXT NOT NULL DEFAULT '',
            changed_by TEXT NOT NULL DEFAULT '',
            changed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    _ensure_history_branch(conn, pg)
    has_rows = conn.execute('SELECT 1 FROM trs_radios LIMIT 1').fetchone()
    if has_rows:
        return
    from trs_seed import TRS_SEED
    bmap = {r['code']: r['id'] for r in conn.execute('SELECT id, code FROM branches').fetchall()}
    for radio_no, model, date, bcode, dept in TRS_SEED:
        conn.execute(
            'INSERT INTO trs_radios (radio_no, model, activated_on, branch_id, dept, updated_by) '
            'VALUES (%s,%s,%s,%s,%s,%s) ON CONFLICT (radio_no) DO NOTHING',
            (radio_no, model, date, bmap.get(bcode), dept, '관리대장(26.08.20)')
        )


def _trs_apply_icn_usage(conn):
    """인천지점 TRS 사용현황(2026-11) 반영: 이스타항공=총괄, 프리죤(노랑)=여객, 회색=램프.
    전화번호(수/발신가능) O 또는 IIS 등록 = 통화가능. 559는 화물파트 소속."""
    plan = {}
    for n in range(301, 309):
        plan[str(n)] = {'dept': '총괄', 'holder': '이스타항공', 'can_call': True}
    for n in (597, 552, 561, 575, 555, 599, 562, 568, 567, 566, 596, 595, 313, 557, 554, 314,
              556, 563, 560, 565, 569, 570, 551, 553, 593, 600, 564, 309, 558):
        plan[str(n)] = {'dept': '여객조업사', 'holder': '프리죤에어포트서비스'}
    plan['575']['memo'] = '램프 불출 예정'
    for n in (572, 573, 594, 574, 576, 577, 598, 571, 310, 311, 312, 550, 578, 579, 580, 581,
              582, 583, 584, 585, 586, 588, 589):
        plan[str(n)] = {'dept': '램프조업사'}
    cargo = conn.execute("SELECT id FROM branches WHERE code='CARGO'").fetchone()
    if cargo:
        plan['559'] = {'branch_id': cargo['id']}
    for radio_no, sets in plan.items():
        row = conn.execute('SELECT id FROM trs_radios WHERE radio_no=%s', (radio_no,)).fetchone()
        if not row:
            continue
        cols = ', '.join(f'{k}=%s' for k in sets)
        conn.execute(f"UPDATE trs_radios SET {cols}, updated_at=NOW(), updated_by='인천 사용현황(26.11)' "
                     f"WHERE id=%s", (*sets.values(), row['id']))
        detail = ' / '.join(
            {'dept': f"사용처 → {sets.get('dept')}", 'holder': f"사용업체 → {sets.get('holder')}",
             'can_call': '통화가능 → 가능', 'memo': f"비고 → {sets.get('memo')}",
             'branch_id': '지점 → 화물파트'}[k] for k in sets)
        conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by) '
                     'VALUES (%s,%s,%s,%s,%s)', (row['id'], radio_no, '일괄수정', detail, '인천 사용현황(26.11)'))


def _trs_mark_callable(conn, radio_nos, source):
    """지정 무전번호들을 통화가능으로 표시 (이미 가능이면 건너뜀) + 변경이력 기록."""
    for no in radio_nos:
        row = conn.execute('SELECT id, can_call FROM trs_radios WHERE radio_no=%s', (str(no),)).fetchone()
        if not row or row['can_call']:
            continue
        conn.execute('UPDATE trs_radios SET can_call=%s, updated_at=NOW(), updated_by=%s WHERE id=%s',
                     (True, source, row['id']))
        conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by) '
                     'VALUES (%s,%s,%s,%s,%s)', (row['id'], str(no), '수정', '통화가능: 불가 → 가능', source))


def _trs_apply_plan(conn, plan, source):
    """{무전번호: {컬럼: 값}} 일괄 반영 + 변경이력 기록. 값이 같으면 건너뜀."""
    labels = {'dept': '사용처', 'holder': '사용업체/담당', 'can_call': '통화가능', 'memo': '비고',
              'model': '단말기종', 'activated_on': '개통일자', 'status': '상태'}
    for no, sets in plan.items():
        row = conn.execute('SELECT * FROM trs_radios WHERE radio_no=%s', (str(no),)).fetchone()
        if not row:
            continue
        row = dict(row)
        sets = {k: v for k, v in sets.items()
                if (bool(row.get(k)) != bool(v) if k == 'can_call' else (row.get(k) or '') != v)}
        if not sets:
            continue
        cols = ', '.join(f'{k}=%s' for k in sets)
        conn.execute(f'UPDATE trs_radios SET {cols}, updated_at=NOW(), updated_by=%s WHERE id=%s',
                     (*sets.values(), source, row['id']))
        fmt = lambda k, v: ('가능' if v else '불가') if k == 'can_call' else (v or '-')
        detail = ' / '.join(f"{labels[k]}: {fmt(k, row.get(k))} → {fmt(k, v)}" for k, v in sets.items())
        conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by) '
                     'VALUES (%s,%s,%s,%s,%s)', (row['id'], str(no), '일괄수정', detail, source))


def _trs_icn_plan_1127():
    """인천지점 무전기현황 최신화(26.11.27): 프리죤 28대 = 여객, CPK 24대(BSA 9 + 램프 15) = 램프.
    단말기종·개통일자는 현황표 기준. 개인 이름·일련번호는 저장하지 않음(지점에서 직접 입력)."""
    old_m, new_m = 'Radger +10', 'Radger +20'
    plan = {}
    for n in (597, 552, 561, 558, 555, 599, 562, 568, 567, 566, 596, 595, 313, 557, 554, 314,
              556, 563, 560, 565, 569, 570, 551, 553, 593, 600, 564, 309):
        plan[n] = {'dept': '여객조업사', 'holder': '프리죤에어포트서비스',
                   'model': old_m, 'activated_on': '2024-08-26'}
    cpk = {572: 'OUT BSA', 573: 'OUT BSA', 594: 'OUT BSA', 574: 'IN BSA', 575: 'BSA · 11/25 불출 완료',
           576: 'IN BSA', 577: 'BSA', 598: 'BSA', 571: 'BSA'}
    cpk.update({n: '램프2팀' for n in (310, 311, 312, 550, 578, 579, 580, 581, 582, 583, 584, 585,
                                     586, 588, 589)})
    for n, memo in cpk.items():
        plan[n] = {'dept': '램프조업사', 'holder': 'CPK', 'memo': memo,
                   'model': old_m, 'activated_on': '2024-08-26'}
    plan[597].update(model=new_m, activated_on='2025-11-11', memo='신형')
    plan[572].update(model=new_m, activated_on='2025-11-11', memo='OUT BSA · 신형')
    for n in (558, 564, 309):
        plan[n].update(model=new_m, activated_on='2026-02-27')
    plan[551]['status'] = '수리중'
    return plan


def _trs_gmp_plan():
    """김포지점 TRS 사용현황(2026-11): 총괄 / FAS=여객(프리죤) / ATS=램프 / 급유·브리핑실=기타."""
    plan = {}
    for no, walkie in ((151, '①'), (152, '②'), (155, '⑤')):
        plan[no] = {'dept': '총괄', 'holder': '이스타항공', 'memo': f'워키 {walkie}'}
    fas = {153: '', 156: 'INTL1', 157: 'CNTR5', 158: 'GATE3', 159: 'CABIN2', 160: 'CNTR4',
           161: 'GATE6', 162: 'INTL3', 163: 'CNTR3', 164: 'CNTR1', 165: 'GATE1', 166: 'CNTR2',
           167: 'A1', 168: 'GATE4', 169: 'INTL4', 170: 'GATE5', 171: 'INTL2', 172: 'CABIN1',
           173: 'INTL5', 174: 'GATE2'}
    for no, walkie in fas.items():
        plan[no] = {'dept': '여객조업사', 'holder': '프리죤에어포트서비스',
                    'memo': f'워키 {walkie}' if walkie else ''}
    for no in (175, 176, 154, *range(177, 188)):
        plan[no] = {'dept': '램프조업사', 'holder': 'ATS'}
    plan[154]['memo'] = '워키 ④'
    plan[188] = {'dept': '기타', 'holder': '급유'}
    plan[189] = {'dept': '기타', 'holder': '브리핑실'}
    for no in (156, 164, 165, 166, 167, 171, 174):
        plan[no]['can_call'] = True
    return plan


def _trs_pus_plan():
    """부산(김해)지점 TRS 보유현황(2026-11): 이스타항공=총괄, 프리죤=여객, SHARP=램프.
    전화번호가 살아있는 것만 통화가능(취소선·X = 불가)."""
    blocked = '수발신차단완료'
    plan = {701: {}, 702: {}, 703: {'memo': 'IFIS 등록번호'}}
    for no in plan:
        plan[no].update(dept='총괄', holder='이스타항공', can_call=True)
    fz = {721: '', 722: '', 723: '', 724: '', 725: '', 704: '', 705: blocked, 706: blocked,
          707: '검색대에서 프리죤 CTC시 사용하기 때문에 삭제하지 말 것 / IFIS 등록번호',
          708: 'CNTR 사용', 709: 'GATE 사용', 733: blocked, 734: blocked, 729: blocked,
          741: blocked, 742: blocked, 743: blocked, 744: blocked, 745: blocked}
    for no, memo in fz.items():
        plan[no] = {'dept': '여객조업사', 'holder': '프리죤에어포트서비스', 'memo': memo}
    for no in (722, 707, 708, 709):
        plan[no]['can_call'] = True
    for no in (726, 727, 728, 710, 711, 730, 731, 732, 712, 713, 714, 715, 716,
               746, 747, 748, 749, 750):
        plan[no] = {'dept': '램프조업사', 'holder': 'SHARP',
                    'memo': '' if no in (726, 727, 728) else blocked}
    return plan


def _trs_cjj_plan():
    """청주지점 TRS 사용현황(2026-09-01 기준): ZE=총괄, KAS=급유(기타), WUT=여객, SHARP=램프.
    20대 모두 010번호가 있어 통화가능."""
    plan = {451: {'dept': '총괄', 'holder': '이스타항공'}, 461: {'dept': '총괄', 'holder': '이스타항공'},
            452: {'dept': '기타', 'holder': 'KAS(급유)'}}
    for no in (453, 454, 455, 456, 457, 458, 459, 460, 462):
        plan[no] = {'dept': '여객조업사', 'holder': 'WUT'}
    for no in range(463, 471):
        plan[no] = {'dept': '램프조업사', 'holder': 'SHARP'}
    for v in plan.values():
        v['can_call'] = True
    return plan


# ── TRS 적정 수량 분석 (운항 스케줄 기반) ────────────────────────────────────────
# 기준: 대구 TRS 배포(안) — 1편 운항 지점 12대 = 총괄 1 + 여객(고정 4 + 편당 4) + 램프(관리자 1 + 편당 2)
TRS_PLAN_DEFAULTS = {
    'chief_fixed': 1,      # 총괄 — 지점장 (고정)
    'chief_staff': 0,      # 총괄 — 출근 인원 수 (지점 직원 근무 인원, 1인 1대)
    'pax_cntr_mgr': 1,     # 여객 고정 — CNTR MGR
    'pax_cntr_agt': 2,     # 여객 고정 — CNTR AGT
    'pax_gate_mgr': 1,     # 여객 고정 — GATE MGR
    'pax_per': 4,          # 여객 동시 1편당 — GATE AGT
    'ramp_fixed': 1,       # 램프 고정 — 관리자
    'ramp_per': 2,         # 램프 동시 1편당
    'win_pax_cntr_dom': 60,    # 여객 카운터 처리시간(분): 국내선 출발 전
    'win_pax_cntr_intl': 120,  # 여객 카운터 처리시간(분): 국제선 출발 전
    'win_pax_gate_dom': 60,    # 여객 게이트 처리시간(분): 국내선 출발 전
    'win_pax_gate_intl': 120,  # 여객 게이트 처리시간(분): 국제선 출발 전
    'win_ramp_dom': 60,        # 램프 게이트 처리시간(분): 국내선 출발 전
    'win_ramp_intl': 60,       # 램프 게이트 처리시간(분): 국제선 출발 전
    'spare_pct': 0,        # 예비율(%)
    'ok_margin': 2,        # 필요 대비 N대 초과 보유 시 '여유'
}
# 예전 처리시간 3개 → 새 6개 (저장된 예전 값은 새 항목들의 값으로 해석)
_TRS_WIN_LEGACY = {'win_pax_dom': ('win_pax_cntr_dom', 'win_pax_gate_dom'),
                   'win_pax_intl': ('win_pax_cntr_intl', 'win_pax_gate_intl'),
                   'win_ramp': ('win_ramp_dom', 'win_ramp_intl')}
DOMESTIC_AIRPORTS = {'GMP', 'CJU', 'PUS', 'CJJ', 'TAE', 'ICN', 'KWJ', 'RSU', 'USN', 'KPO',
                     'MWX', 'YNY', 'WJU', 'HIN', 'KUV'}

# 초기 스케줄: 2026-11-26 DCS 출발편 (결항 제외), 대구는 11-27
_TRS_SCHED_SEED = {
    'CJU': ('2026-11-26', [('202', 'GMP', '07:50'), ('712', 'CJJ', '08:40'), ('252', 'GMP', '09:05'),
            ('282', 'GMP', '09:05'), ('272', 'GMP', '09:25'), ('206', 'GMP', '10:00'), ('208', 'GMP', '11:55'),
            ('210', 'GMP', '12:45'), ('274', 'GMP', '13:15'), ('214', 'GMP', '14:45'), ('284', 'GMP', '16:40'),
            ('276', 'GMP', '17:10'), ('714', 'CJJ', '17:20'), ('216', 'GMP', '17:40'), ('220', 'GMP', '18:35'),
            ('222', 'GMP', '20:30'), ('718', 'CJJ', '20:35'), ('278', 'GMP', '21:10'), ('224', 'GMP', '21:20'),
            ('716', 'CJJ', '21:45'), ('885', 'TPE', '22:40')]),
    'GMP': ('2026-11-26', [('201', 'CJU', '06:45'), ('271', 'CJU', '07:20'), ('205', 'CJU', '08:00'),
            ('293', 'PUS', '09:45'), ('207', 'CJU', '09:50'), ('281', 'CJU', '10:55'), ('273', 'CJU', '11:20'),
            ('887', 'TSA', '11:25'), ('211', 'CJU', '12:50'), ('213', 'CJU', '13:50'), ('215', 'CJU', '14:40'),
            ('275', 'CJU', '15:10'), ('219', 'CJU', '16:40'), ('221', 'CJU', '18:30'), ('283', 'CJU', '18:40'),
            ('277', 'CJU', '19:15'), ('223', 'CJU', '19:35'), ('227', 'CJU', '20:30')]),
    'CJJ': ('2026-11-26', [('711', 'CJU', '06:50'), ('717', 'CJU', '07:10'), ('713', 'CJU', '10:35'),
            ('715', 'CJU', '19:35'), ('781', 'TPE', '23:55')]),
    'PUS': ('2026-11-26', [('292', 'GMP', '06:50'), ('913', 'KIX', '07:55'), ('963', 'OKA', '08:30'),
            ('941', 'FUK', '09:40'), ('975', 'XMN', '11:00'), ('967', 'KMJ', '11:55'), ('915', 'KIX', '14:20'),
            ('951', 'CTS', '14:30'), ('943', 'FUK', '15:50'), ('917', 'CNX', '17:55'), ('981', 'PQC', '19:35'),
            ('921', 'HKG', '21:30'), ('983', 'TPE', '22:00')]),
    'ICN': ('2026-11-26', [('605', 'NRT', '07:15'), ('817', 'YNT', '07:20'), ('621', 'CTS', '07:40'),
            ('645', 'FUK', '08:40'), ('601', 'NRT', '08:40'), ('611', 'KIX', '09:05'), ('625', 'CTS', '09:10'),
            ('891', 'XMN', '09:30'), ('615', 'KIX', '09:55'), ('671', 'TKS', '10:10'), ('631', 'OKA', '11:25'),
            ('647', 'FUK', '12:40'), ('623', 'CTS', '14:35'), ('613', 'KIX', '15:05'), ('603', 'NRT', '15:20'),
            ('651', 'KOJ', '15:35'), ('607', 'NRT', '16:10'), ('511', 'BKK', '17:05'), ('581', 'PQC', '17:20'),
            ('517', 'CNX', '17:25'), ('649', 'FUK', '18:15'), ('861', 'HKG', '19:15'), ('535', 'MDC', '20:25'),
            ('561', 'CXR', '20:50'), ('593', 'DAD', '20:55'), ('871', 'PVG', '23:30')]),
    'TAE': ('2026-11-27', [('351', 'DYG', '11:15')]),
}
# 지점별 추가 항목 (김해·인천 TRS 추가 리스 요청 문서 기준)
_TRS_ADJ_SEED = [
    ('PUS', '램프조업사', 5, 'RAMP BUS 5대 (버스 1대당 1대)'),
    ('PUS', '램프조업사', 1, 'BSA 국내/국제 청사 분리'),
    ('PUS', '램프조업사', 1, 'CLEANING TEAM'),
    ('PUS', '여객조업사', 1, 'CNTR MGR 국내/국제 청사 분리'),
    ('ICN', '램프조업사', 3, 'CLEANING TEAM 3'),
    ('ICN', '램프조업사', 5, 'BSA 총 6대 (여객동/탑승동 분리, 41·44·50~52 벨트) — 기본 1 제외'),
]


def _ensure_history_branch(conn, pg):
    """trs_history 에 branch_id 열 추가 — 기준 변경·삭제처럼 무전기 행이 없는 이력도 지점별로 묶기 위함."""
    if pg:
        conn.execute('ALTER TABLE trs_history ADD COLUMN IF NOT EXISTS branch_id INTEGER')
    else:
        cols = [r[1] for r in conn.execute('PRAGMA table_info(trs_history)').fetchall()]
        if 'branch_id' not in cols:
            conn.execute('ALTER TABLE trs_history ADD COLUMN branch_id INTEGER')


def _ensure_adjust_per_flight(conn, pg):
    """기준 항목 테이블(trs_adjust) 열 보강: 유형(0=고정, 1=동시 1편당)·비고·표시 순서."""
    cols_def = {'per_flight': 'INTEGER NOT NULL DEFAULT 0',
                'note': "TEXT NOT NULL DEFAULT ''",
                'sort_order': 'INTEGER NOT NULL DEFAULT 0'}
    if pg:
        for c, d in cols_def.items():
            conn.execute(f'ALTER TABLE trs_adjust ADD COLUMN IF NOT EXISTS {c} {d}')
    else:
        cols = [r[1] for r in conn.execute('PRAGMA table_info(trs_adjust)').fetchall()]
        for c, d in cols_def.items():
            if c not in cols:
                conn.execute(f'ALTER TABLE trs_adjust ADD COLUMN {c} {d}')


# 지점 기준 항목의 기본 구성 (구분, 이름, 동시 1편당 여부, 기본 수량 키) — 지점마다 이름·유형·수량을 바꿀 수 있음
TRS_DEFAULT_ITEMS = [
    ('총괄', '지점장', 0, 'chief_fixed'),
    ('총괄', '출근 인원', 0, 'chief_staff'),
    ('여객조업사', 'CNTR MGR', 0, 'pax_cntr_mgr'),
    ('여객조업사', 'CNTR AGT', 0, 'pax_cntr_agt'),
    ('여객조업사', 'GATE MGR', 0, 'pax_gate_mgr'),
    ('여객조업사', 'GATE AGT', 1, 'pax_per'),
    ('램프조업사', '관리자', 0, 'ramp_fixed'),
    ('램프조업사', '램프', 1, 'ramp_per'),
]
TRS_ITEMS_MARKER = 'items_v2'     # 'b<지점id>:items_v2' 가 있으면 그 지점은 기준 항목을 전부 trs_adjust 행으로 관리


def _trs_dedupe_items(conn):
    """같은 지점에 완전히 같은 기준 항목(구분·이름·수량·유형·비고)이 여러 줄이면 첫 줄만 남김.
    (기준 저장 요청이 동시에 두 번 처리돼 목록이 통째로 두 배가 된 경우 복구용)"""
    conn.execute('DELETE FROM trs_adjust WHERE id NOT IN ('
                 'SELECT MIN(id) FROM trs_adjust GROUP BY branch_id, dept, memo, qty, per_flight, note)')


def _trs_items_unify(conn, pg):
    """기본 기준 항목(지점장·CNTR MGR…)도 지점별 편집 가능한 행으로 전환 (1회, 지점별 표시로 중복 방지).
    각 국내 지점의 현재 값(초기값 + 지점 저장값, 예전 '여객 고정' 합계 포함)을 그대로 행으로 옮겨 결과 불변."""
    _ensure_adjust_per_flight(conn, pg)
    rows = conn.execute('SELECT k, v FROM trs_plan_settings').fetchall()
    stored = {r['k']: r['v'] for r in rows}
    num = lambda v: float(v) if '.' in str(v) else int(v)
    for b in conn.execute('SELECT id, code FROM branches').fetchall():
        bid = b['id']
        if b['code'] not in DOMESTIC_AIRPORTS or f'b{bid}:{TRS_ITEMS_MARKER}' in stored:
            continue
        vals = dict(TRS_PLAN_DEFAULTS)
        for k in TRS_PLAN_DEFAULTS:
            for key in (k, f'b{bid}:{k}'):          # 공통(있다면) → 지점 순으로 덮어씀
                if key in stored:
                    try:
                        vals[k] = num(stored[key])
                    except ValueError:
                        pass
        for key in ('pax_fixed', f'b{bid}:pax_fixed'):  # 예전 '여객 고정' 합계
            if key in stored and f'b{bid}:pax_cntr_agt' not in stored:
                try:
                    vals['pax_cntr_agt'] = max(num(stored[key]) - vals['pax_cntr_mgr'] - vals['pax_gate_mgr'], 0)
                except ValueError:
                    pass
        conn.execute('UPDATE trs_adjust SET sort_order = 100 + id WHERE branch_id=%s', (bid,))
        for i, (dept, name, per, key) in enumerate(TRS_DEFAULT_ITEMS):
            conn.execute('INSERT INTO trs_adjust (branch_id, dept, qty, memo, per_flight, note, sort_order) '
                         'VALUES (%s,%s,%s,%s,%s,%s,%s)',
                         (bid, dept, int(round(vals[key])), name, per, '', i))
        conn.execute('INSERT INTO trs_plan_settings (k, v) VALUES (%s,%s)', (f'b{bid}:{TRS_ITEMS_MARKER}', '1'))


def _ensure_trs_plan_tables(conn, pg):
    pk = 'SERIAL PRIMARY KEY' if pg else 'INTEGER PRIMARY KEY'
    conn.execute('''CREATE TABLE IF NOT EXISTS trs_plan_settings (
                        k TEXT PRIMARY KEY, v TEXT NOT NULL DEFAULT '')''')
    conn.execute(f'''CREATE TABLE IF NOT EXISTS trs_sched (
                        id {pk}, branch_id INTEGER NOT NULL, flight_no TEXT NOT NULL DEFAULT '',
                        dest TEXT NOT NULL DEFAULT '', std TEXT NOT NULL DEFAULT '',
                        is_intl INTEGER NOT NULL DEFAULT 0, basis_date TEXT NOT NULL DEFAULT '')''')
    conn.execute(f'''CREATE TABLE IF NOT EXISTS trs_adjust (
                        id {pk}, branch_id INTEGER NOT NULL, dept TEXT NOT NULL DEFAULT '',
                        qty INTEGER NOT NULL DEFAULT 0, memo TEXT NOT NULL DEFAULT '',
                        per_flight INTEGER NOT NULL DEFAULT 0)''')
    _ensure_adjust_per_flight(conn, pg)
    bmap = {r['code']: r['id'] for r in conn.execute('SELECT id, code FROM branches').fetchall()}
    if not conn.execute('SELECT 1 FROM trs_sched LIMIT 1').fetchone():
        for code, (basis, flights) in _TRS_SCHED_SEED.items():
            if code not in bmap:
                continue
            for fno, dest, std in flights:
                conn.execute('INSERT INTO trs_sched (branch_id, flight_no, dest, std, is_intl, basis_date) '
                             'VALUES (%s,%s,%s,%s,%s,%s)',
                             (bmap[code], fno, dest, std, 0 if dest in DOMESTIC_AIRPORTS else 1, basis))
    if not conn.execute('SELECT 1 FROM trs_adjust LIMIT 1').fetchone():
        for code, dept, qty, memo in _TRS_ADJ_SEED:
            if code in bmap:
                conn.execute('INSERT INTO trs_adjust (branch_id, dept, qty, memo) VALUES (%s,%s,%s,%s)',
                             (bmap[code], dept, qty, memo))


def _trs_fold_common_settings(conn):
    """'공통' 기준 폐지: 저장돼 있던 공통값을 각 국내 지점에 (그 지점이 따로 안 정한 항목만) 복사한 뒤 공통값 삭제.
    → 지점별 결과는 그대로 유지. 여러 번 실행해도 안전."""
    rows = conn.execute('SELECT k, v FROM trs_plan_settings').fetchall()
    common = [(r['k'], r['v']) for r in rows if not r['k'].startswith('b')]
    if not common:
        return
    have = {r['k'] for r in rows}
    bids = [r['id'] for r in conn.execute('SELECT id, code FROM branches').fetchall() if r['code'] in DOMESTIC_AIRPORTS]
    for bid in bids:
        for k, v in common:
            if f'b{bid}:{k}' not in have:
                conn.execute('INSERT INTO trs_plan_settings (k, v) VALUES (%s,%s)', (f'b{bid}:{k}', v))
    for k, _ in common:
        conn.execute('DELETE FROM trs_plan_settings WHERE k=%s', (k,))


def _trs_cju_plan():
    """제주지점 신규 TRS 관리대장(2026-11): 이스타=총괄, 여객, 램프, 급유=기타.
    통화가능은 별도 확정 목록(trs_cju_callable_fix_2611)을 유지하므로 여기서 건드리지 않음."""
    plan = {}
    for no in (901, 902, 903, 951, 952, 953, 954):
        plan[no] = {'dept': '총괄', 'holder': '이스타항공', 'memo': 'OFC'}
    for no in (904, 905, 906, *range(955, 972)):
        plan[no] = {'dept': '여객조업사'}
    for no in (907, 908, 909, 910, *range(972, 990)):
        plan[no] = {'dept': '램프조업사'}
    plan[990] = {'dept': '기타', 'holder': '급유'}
    return plan


def _trs_tae_plan():
    """대구지점 TRS 보유현황(2026-10 기준): 이스타항공=총괄, WUT=여객, JAS=램프.
    '수발신 가능'(010번호 보유) 751~754만 통화가능."""
    plan = {751: {'dept': '총괄', 'holder': '이스타항공'}}
    for no in range(752, 760):
        plan[no] = {'dept': '여객조업사', 'holder': 'WUT'}
    for no in (760, 761, 762):
        plan[no] = {'dept': '램프조업사', 'holder': 'JAS'}
    for no in (751, 752, 753, 754):
        plan[no]['can_call'] = True
    return plan


# 제주: 아이디스파워텔 2026년 11월 고지서(10월 사용분)에서 010사용료가 청구된 무전기
TRS_CJU_CALLABLE_2611 = [*range(901, 906), *range(951, 961), *range(962, 972)]


def _trs_fix_freezone_name(conn):
    """사용업체명 오기 수정: 프리존에어포트서비스 → 프리죤에어포트서비스."""
    old, new = '프리존에어포트서비스', '프리죤에어포트서비스'
    rows = conn.execute('SELECT id, radio_no FROM trs_radios WHERE holder=%s', (old,)).fetchall()
    for r in rows:
        conn.execute("UPDATE trs_radios SET holder=%s, updated_at=NOW() WHERE id=%s", (new, r['id']))
        conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by) '
                     'VALUES (%s,%s,%s,%s,%s)',
                     (r['id'], r['radio_no'], '수정', f'사용업체/담당: {old} → {new}', '업체명 오기 수정'))


# ── DB 초기화 ─────────────────────────────────────────────────────────────────

def _add_form_types_1229(conn, pg):
    """운송양식 추가(26.12.29): Exit-Seat Sticker 를 Kor/Eng 로 구분(기존 항목은 신청 숨김, 재고·이력 보존),
    Pet Cage(Box) 추가. 이미 있으면 건너뜀(여러 번 실행해도 안전)."""
    t = 'TRUE' if pg else '1'
    base = conn.execute("SELECT unit, unit_detail, unit_price, min_threshold, sort_order "
                        "FROM form_types WHERE name=%s", ('Exit-Seat Sticker',)).fetchone()
    if base:
        conn.execute(f"UPDATE form_types SET request_hidden={t} WHERE name=%s", ('Exit-Seat Sticker',))
        so = base['sort_order']
        for i, nm in enumerate(('Exit-Seat Sticker(Kor)', 'Exit-Seat Sticker(Eng)'), 1):
            if conn.execute("SELECT 1 FROM form_types WHERE name=%s", (nm,)).fetchone():
                continue
            conn.execute("UPDATE form_types SET sort_order = sort_order + 1 WHERE sort_order > %s", (so + i - 1,))
            conn.execute(f"INSERT INTO form_types (name, unit, unit_detail, unit_price, min_threshold, sort_order, is_active) "
                         f"VALUES (%s,%s,%s,%s,%s,%s,{t})",
                         (nm, base['unit'], base['unit_detail'], base['unit_price'], base['min_threshold'], so + i))
    if not conn.execute("SELECT 1 FROM form_types WHERE name=%s", ('Pet Cage(Box)',)).fetchone():
        mx = conn.execute("SELECT MAX(sort_order) AS m FROM form_types").fetchone()['m'] or 0
        conn.execute(f"INSERT INTO form_types (name, unit, unit_detail, unit_price, min_threshold, sort_order, is_active) "
                     f"VALUES (%s,%s,%s,%s,%s,%s,{t})", ('Pet Cage(Box)', '묶음', '20개', 0, 1, mx + 1))


def _ensure_catalog_prices(conn):
    """운송아이템 단가 테이블 — catalog_defs 는 트래픽이 많아 ALTER 대신 별도 테이블."""
    conn.execute('CREATE TABLE IF NOT EXISTS catalog_item_prices ('
                 'item_code TEXT PRIMARY KEY, unit_price INTEGER NOT NULL DEFAULT 0)')


def _seed_catalog_prices_0105(conn):
    """운송아이템 단가 1차 입력(27.01.05, 공항서비스팀 요청). 이름·카테고리로 매칭, 이미 단가가 있으면 건너뜀.
    반환: [(아이템명, 단가)] 적용 목록."""
    import re as _re
    norm = lambda v: _re.sub(r'\s+', '', (v or '')).lower()
    rules = [  # (조건, 단가) — 위에서부터 처음 맞는 규칙 적용
        (lambda n, c, d: '보드마카' in n, 100000),
        (lambda n, c, d: '테스트유닛' in n, 840000),
        (lambda n, c, d: '약관거치대' in n, 14000),
        (lambda n, c, d: '구제접수처' in n and '카운터형' in n, 20000),
        (lambda n, c, d: '마감' in n, 60000),
        (lambda n, c, d: '카운터종합안내문' in n, 20000),
        (lambda n, c, d: 'correction' in d or 'corr' in n, 20000),
        (lambda n, c, d: c == '스탠션' and n.startswith('고정형'), 145000),
        (lambda n, c, d: c == 'x-banner', 80000),
    ]
    priced = {r['item_code'] for r in conn.execute('SELECT item_code FROM catalog_item_prices').fetchall()}
    applied = []
    for it in conn.execute('SELECT code, name, cat, sub_desc FROM catalog_defs WHERE user_deleted IS NOT TRUE').fetchall():
        if it['code'] in priced:
            continue
        n, c, d = norm(it['name']), norm(it['cat']), norm(it['sub_desc'])
        for cond, price in rules:
            if cond(n, c, d):
                conn.execute('INSERT INTO catalog_item_prices (item_code, unit_price) VALUES (%s,%s)', (it['code'], price))
                applied.append((it['name'], price))
                break
    return applied


def _get_catalog_prices(conn):
    try:
        return {r['item_code']: r['unit_price'] for r in conn.execute(
            'SELECT item_code, unit_price FROM catalog_item_prices').fetchall()}
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        return {}


def _set_item_price(conn, item_code, raw):
    """관리자 아이템 저장 시 단가 반영. 빈칸이면 0(미입력)."""
    try:
        price = max(0, int(str(raw or '0').replace(',', '').strip() or 0))
    except ValueError:
        price = 0
    try:
        _ensure_catalog_prices(conn)
        conn.execute('DELETE FROM catalog_item_prices WHERE item_code=%s', (item_code,))
        conn.execute('INSERT INTO catalog_item_prices (item_code, unit_price) VALUES (%s,%s)', (item_code, price))
        conn.commit()
    except Exception as _e:
        try:
            conn.rollback()
        except Exception:
            pass
        print(f'[set_item_price] {_e}')


def init_db():
    global _DB_INITIALIZED
    if _DB_INITIALIZED:
        return
    # init_db 전용 직접 연결 — 풀을 거치지 않아 teardown과 충돌 없음
    if USE_SQLITE:
        _raw = sqlite3.connect(SQLITE_DB)
        _raw.row_factory = sqlite3.Row
        conn = _SQLiteDB(_raw)
    else:
        conn = _acquire_pg_db()
        # 1회성 데이터 마이그레이션 — fast-path 이전에 실행해야 PG에서도 적용됨
        try:
            conn.execute('''
                CREATE TABLE IF NOT EXISTS _migrations (
                    name TEXT PRIMARY KEY,
                    applied_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            conn.commit()
            _mig_pg = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('null_initial_passwords',)
            ).fetchone()
            if not _mig_pg:
                conn.execute('UPDATE users SET password_changed_at=NULL')
                conn.execute(
                    "INSERT INTO _migrations (name) VALUES (%s)", ('null_initial_passwords',)
                )
                conn.commit()
            _mig_clear = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('clear_test_data',)
            ).fetchone()
            if not _mig_clear:
                for _tbl in [
                    'form_supply_request_items', 'form_supply_requests',
                    'catalog_request_items', 'catalog_requests',
                    'transfer_requests', 'transactions',
                    'inventory', 'notifications', 'access_logs', 'flight_schedule',
                ]:
                    try:
                        conn.execute(f'DELETE FROM {_tbl}')
                    except Exception:
                        pass
                conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('clear_test_data',))
                conn.commit()
            _mig_tae = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_branch_tae',)
            ).fetchone()
            if not _mig_tae:
                conn.execute(
                    "INSERT INTO branches (code, name, type) VALUES (%s,%s,%s) ON CONFLICT(code) DO NOTHING",
                    ('TAE', '대구', 'DOM')
                )
                conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_branch_tae',))
                conn.commit()
            _mig_snoopy = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_snoopy_dom_form_types',)
            ).fetchone()
            if not _mig_snoopy:
                try:
                    for _base_name, _new_name in [
                        ('PREMIUM TAG(D/S)', 'PREMIUM TAG(D/S, SNOOPY, DOM)'),
                        ('FRAGILE TAG(NEW)', 'FRAGILE TAG(NEW, SNOOPY, DOM)'),
                        ('HEAVY TAG',        'HEAVY TAG(SNOOPY, DOM)'),
                    ]:
                        _exists = conn.execute(
                            "SELECT 1 FROM form_types WHERE name=%s", (_new_name,)
                        ).fetchone()
                        if _exists:
                            continue
                        _base = conn.execute(
                            "SELECT unit, unit_detail, unit_price, min_threshold, sort_order "
                            "FROM form_types WHERE name=%s", (_base_name,)
                        ).fetchone()
                        if _base:
                            conn.execute(
                                "UPDATE form_types SET sort_order = sort_order + 1 WHERE sort_order > %s",
                                (_base['sort_order'],)
                            )
                            conn.execute(
                                "INSERT INTO form_types "
                                "(name, unit, unit_detail, unit_price, min_threshold, sort_order, is_active) "
                                "VALUES (%s,%s,%s,%s,%s,%s,TRUE) ON CONFLICT (name) DO NOTHING",
                                (_new_name, _base['unit'], _base['unit_detail'], _base['unit_price'],
                                 _base['min_threshold'], _base['sort_order'] + 1)
                            )
                        else:
                            print(f'[data_migration/snoopy] base form_type not found: {_base_name!r}')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_snoopy_dom_form_types',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/snoopy] {_e}')
            _mig_reqhide = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_form_types_request_hidden',)
            ).fetchone()
            _mig_catprice = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_catalog_prices_0105',)
            ).fetchone()
            if not _mig_catprice:
                try:
                    _ensure_catalog_prices(conn)
                    _applied = _seed_catalog_prices_0105(conn)
                    print(f'[data_migration/catalog_prices] {len(_applied)}: {_applied}')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_catalog_prices_0105',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/catalog_prices] {_e}')
            _mig_ft1229 = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_form_types_1229',)
            ).fetchone()
            if not _mig_ft1229 and _mig_reqhide:
                try:
                    _add_form_types_1229(conn, pg=True)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_form_types_1229',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/form_types_1229] {_e}')
            if not _mig_reqhide:
                try:
                    conn.execute(
                        "ALTER TABLE form_types ADD COLUMN IF NOT EXISTS "
                        "request_hidden BOOLEAN NOT NULL DEFAULT FALSE"
                    )
                    # 기존에 신청 화면에서만 이름으로 숨겨오던 항목들을 컬럼 기반으로 이전
                    for _name in (
                        '악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)',
                        '보호자 서약서 (DECLARATION OF PARENT GUARDIAN)',
                        '총기인수인계서 (Firearm handover form)',
                        'NOTOC',
                    ):
                        conn.execute(
                            "UPDATE form_types SET request_hidden=TRUE WHERE name=%s", (_name,)
                        )
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_form_types_request_hidden',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/request_hidden] {_e}')
            _mig_cf2 = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_catalog_custom_fields_tables',)
            ).fetchone()
            if not _mig_cf2:
                try:
                    # catalog_defs/catalog_request_items는 트래픽이 많아 ALTER TABLE이
                    # 락 경합으로 실패하기 쉬움 — 별도의 새 테이블을 만들면 기존 테이블에
                    # 락을 전혀 잡지 않아도 돼서 경합 자체가 생기지 않음
                    conn.execute('''
                        CREATE TABLE IF NOT EXISTS catalog_item_fields (
                            item_code     TEXT PRIMARY KEY,
                            custom_fields TEXT NOT NULL DEFAULT ''
                        )
                    ''')
                    conn.execute('''
                        CREATE TABLE IF NOT EXISTS catalog_request_item_fields (
                            request_item_id      INTEGER PRIMARY KEY,
                            custom_fields_answer TEXT NOT NULL DEFAULT ''
                        )
                    ''')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_catalog_custom_fields_tables',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/custom_fields_tables] {_e}')
            _mig_opt = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_catalog_item_options_table',)
            ).fetchone()
            if not _mig_opt:
                try:
                    # 아이템별 '신청 시 노출 항목'(요청언어/시안 이미지/요청 문구) 설정 — 별도 테이블
                    conn.execute('''
                        CREATE TABLE IF NOT EXISTS catalog_item_options (
                    item_code TEXT PRIMARY KEY,
                    options   TEXT NOT NULL DEFAULT ''
                )
                    ''')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_catalog_item_options_table',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/item_options_table] {_e}')
            _mig_trs = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_trs_radios',)
            ).fetchone()
            if not _mig_trs:
                try:
                    _ensure_trs_tables(conn, pg=True)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_trs_radios',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_radios] {_e}')
            _mig_trs_icn = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_icn_usage_2611',)
            ).fetchone()
            if not _mig_trs_icn:
                try:
                    _trs_apply_icn_usage(conn)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_icn_usage_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_icn_usage] {_e}')
            _mig_trs_fz = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_fix_freezone_name',)
            ).fetchone()
            if not _mig_trs_fz:
                try:
                    _trs_fix_freezone_name(conn)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_fix_freezone_name',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_fix_freezone_name] {_e}')
            _mig_trs_cju = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_cju_callable_2611',)
            ).fetchone()
            if not _mig_trs_cju:
                try:
                    _trs_mark_callable(conn, TRS_CJU_CALLABLE_2611, '제주 사용료 고지서(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_cju_callable_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_cju_callable] {_e}')
            _mig_trs_gmp = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_gmp_usage_2611',)
            ).fetchone()
            if not _mig_trs_gmp:
                try:
                    _trs_apply_plan(conn, _trs_gmp_plan(), '김포 사용현황(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_gmp_usage_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_gmp_usage] {_e}')
            _mig_trs_pus = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_pus_usage_2611',)
            ).fetchone()
            if not _mig_trs_pus:
                try:
                    _trs_apply_plan(conn, _trs_pus_plan(), '부산 보유현황(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_pus_usage_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_pus_usage] {_e}')
            _mig_trs_cjj = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_cjj_usage_2611',)
            ).fetchone()
            if not _mig_trs_cjj:
                try:
                    _trs_apply_plan(conn, _trs_cjj_plan(), '청주 사용현황(26.09)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_cjj_usage_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_cjj_usage] {_e}')
            _mig_trs_tae = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_tae_usage_2611',)
            ).fetchone()
            if not _mig_trs_tae:
                try:
                    _trs_apply_plan(conn, _trs_tae_plan(), '대구 보유현황(26.10)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_tae_usage_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_tae_usage] {_e}')
            _mig_trs_cjj_call = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_cjj_callable_fix_2611',)
            ).fetchone()
            if not _mig_trs_cjj_call:
                try:
                    # 청주 통화가능은 452·455·456·462 4대뿐 (사용현황표의 010번호 기준 20대 → 정정)
                    _ok = {452, 455, 456, 462}
                    _trs_apply_plan(conn, {n: {'can_call': n in _ok} for n in range(451, 471)},
                                    '청주 통화가능 정정(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_cjj_callable_fix_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_cjj_callable_fix] {_e}')
            _mig_trs_cju_call = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_cju_callable_fix_2611',)
            ).fetchone()
            if not _mig_trs_cju_call:
                try:
                    # 제주 통화가능 확정 목록 24대 (고지서 기준 25대에서 957 제외)
                    _ok = {901, 902, 903, 904, 905, 951, 952, 953, 954, 955, 956, 958, 959, 960,
                           962, 963, 964, 965, 966, 967, 968, 969, 970, 971}
                    _cju = [*range(901, 911), *range(951, 991)]
                    _trs_apply_plan(conn, {n: {'can_call': n in _ok} for n in _cju},
                                    '제주 통화가능 정정(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_cju_callable_fix_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_cju_callable_fix] {_e}')
            _mig_trs_cju_use = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_cju_usage_2611',)
            ).fetchone()
            if not _mig_trs_cju_use:
                try:
                    _trs_apply_plan(conn, _trs_cju_plan(), '제주 관리대장(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_cju_usage_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_cju_usage] {_e}')
            _mig_trs_cju_call2 = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_cju_callable_ledger_2611',)
            ).fetchone()
            if not _mig_trs_cju_call2:
                try:
                    # 제주 신규 관리대장(26.11) 기준 통화가능 27대: 901~906, 951~971
                    _ok = {*range(901, 907), *range(951, 972)}
                    _cju = [*range(901, 911), *range(951, 991)]
                    _trs_apply_plan(conn, {n: {'can_call': n in _ok} for n in _cju},
                                    '제주 관리대장(26.11)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_cju_callable_ledger_2611',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_cju_callable_ledger] {_e}')
            _mig_trs_plan = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('add_trs_plan_tables',)
            ).fetchone()
            if not _mig_trs_plan:
                try:
                    _ensure_trs_plan_tables(conn, pg=True)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('add_trs_plan_tables',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_plan_tables] {_e}')
            _mig_trs_fold = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_plan_fold_common',)
            ).fetchone()
            if not _mig_trs_fold:
                try:
                    _trs_fold_common_settings(conn)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_plan_fold_common',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_plan_fold_common] {_e}')
            _mig_trs_adjpf = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_adjust_per_flight',)
            ).fetchone()
            if not _mig_trs_adjpf:
                try:
                    _ensure_adjust_per_flight(conn, pg=True)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_adjust_per_flight',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_adjust_per_flight] {_e}')
            _mig_trs_items = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_items_unify',)
            ).fetchone()
            if not _mig_trs_items:
                try:
                    _trs_items_unify(conn, pg=True)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_items_unify',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_items_unify] {_e}')
            _mig_trs_dedupe = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_adjust_dedupe_1127',)
            ).fetchone()
            if not _mig_trs_dedupe:
                try:
                    _trs_dedupe_items(conn)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_adjust_dedupe_1127',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_adjust_dedupe] {_e}')
            _mig_trs_hb = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_history_branch',)
            ).fetchone()
            if not _mig_trs_hb:
                try:
                    _ensure_history_branch(conn, pg=True)
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_history_branch',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_history_branch] {_e}')
            _mig_trs_icn2 = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('trs_icn_sheet_1127',)
            ).fetchone()
            if not _mig_trs_icn2:
                try:
                    _trs_apply_plan(conn, _trs_icn_plan_1127(), '인천 현황표(26.11.27)')
                    conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('trs_icn_sheet_1127',))
                    conn.commit()
                except Exception as _e:
                    conn.rollback()
                    print(f'[data_migration/trs_icn_sheet_1127] {_e}')
        except Exception as _e:
            print(f'[data_migration] {_e}')
        # Fast-path: DB가 이미 초기화되어 있으면 DDL 쿼리 전부 건너뜀
        try:
            row = conn.execute("SELECT 1 FROM branches LIMIT 1").fetchone()
            if row is not None:
                _DB_INITIALIZED = True
                conn.close()
                return
        except Exception:
            pass
    try:
        if USE_SQLITE:
            conn.execute('''
                CREATE TABLE IF NOT EXISTS branches (
                    id   INTEGER PRIMARY KEY,
                    code TEXT NOT NULL UNIQUE,
                    name TEXT NOT NULL,
                    type TEXT NOT NULL
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS form_types (
                    id            INTEGER PRIMARY KEY,
                    name          TEXT NOT NULL UNIQUE,
                    unit          TEXT NOT NULL,
                    unit_detail   TEXT,
                    unit_price    INTEGER DEFAULT 0,
                    min_threshold INTEGER DEFAULT 2,
                    sort_order    INTEGER NOT NULL DEFAULT 999,
                    is_active     INTEGER NOT NULL DEFAULT 1,
                    memo          TEXT NOT NULL DEFAULT '',
                    request_hidden INTEGER NOT NULL DEFAULT 0
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS inventory (
                    id            INTEGER PRIMARY KEY,
                    branch_id     INTEGER NOT NULL,
                    form_type_id  INTEGER NOT NULL,
                    quantity      INTEGER DEFAULT 0,
                    last_updated  TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (branch_id)    REFERENCES branches(id),
                    FOREIGN KEY (form_type_id) REFERENCES form_types(id),
                    UNIQUE(branch_id, form_type_id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS transactions (
                    id               INTEGER PRIMARY KEY,
                    type             TEXT NOT NULL,
                    form_type_id     INTEGER NOT NULL,
                    from_branch_id   INTEGER,
                    to_branch_id     INTEGER,
                    quantity         INTEGER NOT NULL,
                    notes            TEXT,
                    created_by       TEXT,
                    created_at       TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    period_month     TEXT,
                    transaction_date DATE DEFAULT (date('now')),
                    FOREIGN KEY (form_type_id)   REFERENCES form_types(id),
                    FOREIGN KEY (from_branch_id) REFERENCES branches(id),
                    FOREIGN KEY (to_branch_id)   REFERENCES branches(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS users (
                    id                  INTEGER PRIMARY KEY,
                    username            TEXT NOT NULL UNIQUE,
                    password            TEXT NOT NULL,
                    branch_id           INTEGER,
                    role                TEXT DEFAULT 'staff',
                    failed_attempts     INTEGER NOT NULL DEFAULT 0,
                    locked_until        TIMESTAMP,
                    last_login_at       TIMESTAMP,
                    password_changed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (branch_id) REFERENCES branches(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS access_logs (
                    id          INTEGER PRIMARY KEY,
                    user_id     INTEGER,
                    username    TEXT,
                    action      TEXT NOT NULL,
                    target_info TEXT,
                    ip_address  TEXT,
                    created_at  TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS transfer_requests (
                    id              INTEGER PRIMARY KEY,
                    from_branch_id  INTEGER NOT NULL,
                    to_branch_id    INTEGER NOT NULL,
                    form_type_id    INTEGER NOT NULL,
                    quantity        INTEGER NOT NULL,
                    notes           TEXT,
                    status          TEXT DEFAULT 'PENDING',
                    reject_reason   TEXT,
                    requested_by    TEXT NOT NULL,
                    approved_by     TEXT,
                    created_at      TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at      TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (from_branch_id) REFERENCES branches(id),
                    FOREIGN KEY (to_branch_id)   REFERENCES branches(id),
                    FOREIGN KEY (form_type_id)   REFERENCES form_types(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS notifications (
                    id                  INTEGER PRIMARY KEY,
                    branch_id           INTEGER NOT NULL,
                    message             TEXT NOT NULL,
                    transfer_request_id INTEGER,
                    is_read             INTEGER DEFAULT 0,
                    created_at          TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (branch_id) REFERENCES branches(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS flight_schedule (
                    id           INTEGER PRIMARY KEY,
                    branch_id    INTEGER NOT NULL,
                    year_month   TEXT NOT NULL,
                    flight_count INTEGER NOT NULL DEFAULT 0,
                    updated_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(branch_id, year_month),
                    FOREIGN KEY (branch_id) REFERENCES branches(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_branch_items (
                    id         INTEGER PRIMARY KEY,
                    branch_id  INTEGER NOT NULL,
                    item_code  TEXT NOT NULL,
                    quantity   INTEGER DEFAULT 1,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (branch_id) REFERENCES branches(id),
                    UNIQUE(branch_id, item_code)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_defs (
                    code          TEXT PRIMARY KEY,
                    img           TEXT NOT NULL,
                    name          TEXT NOT NULL,
                    cat           TEXT NOT NULL,
                    sub_desc      TEXT NOT NULL DEFAULT '',
                    sort_order    INTEGER NOT NULL DEFAULT 0,
                    img_data      TEXT NOT NULL DEFAULT '',
                    user_deleted  INTEGER NOT NULL DEFAULT 0
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_item_fields (
                    item_code     TEXT PRIMARY KEY,
                    custom_fields TEXT NOT NULL DEFAULT ''
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_item_options (
                    item_code TEXT PRIMARY KEY,
                    options   TEXT NOT NULL DEFAULT ''
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_request_item_fields (
                    request_item_id      INTEGER PRIMARY KEY,
                    custom_fields_answer TEXT NOT NULL DEFAULT ''
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_requests (
                    id            INTEGER PRIMARY KEY,
                    branch_id     INTEGER NOT NULL REFERENCES branches(id),
                    status        TEXT NOT NULL DEFAULT 'draft',
                    notes         TEXT DEFAULT '',
                    reject_reason TEXT DEFAULT '',
                    created_at    TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at    TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_request_items (
                    id                 INTEGER PRIMARY KEY,
                    request_id         INTEGER NOT NULL REFERENCES catalog_requests(id),
                    item_code          TEXT NOT NULL,
                    quantity           INTEGER DEFAULT 1,
                    custom_img_data    TEXT DEFAULT '',
                    custom_text        TEXT DEFAULT '',
                    item_name          TEXT DEFAULT '',
                    item_cat           TEXT DEFAULT '',
                    item_status        TEXT NOT NULL DEFAULT 'pending',
                    item_reject_reason TEXT DEFAULT '',
                    request_reason     TEXT DEFAULT '',
                    request_lang       TEXT DEFAULT '',
                    UNIQUE(request_id, item_code)
                )
            ''')
            # ── 운송양식 공급 신청 시스템 ─────────────────────────────
            conn.execute('''
                CREATE TABLE IF NOT EXISTS form_supply_settings (
                    id           INTEGER PRIMARY KEY,
                    period_start TEXT NOT NULL,
                    period_end   TEXT NOT NULL,
                    is_enabled   INTEGER DEFAULT 1,
                    created_by   TEXT NOT NULL,
                    updated_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    eligible_branch_ids TEXT NOT NULL DEFAULT ''
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS form_supply_requests (
                    id            INTEGER PRIMARY KEY,
                    branch_id     INTEGER NOT NULL,
                    status        TEXT DEFAULT 'pending',
                    notes         TEXT DEFAULT '',
                    reject_reason TEXT DEFAULT '',
                    requested_by  TEXT NOT NULL,
                    processed_by  TEXT DEFAULT '',
                    processed_at  TIMESTAMP,
                    created_at    TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at    TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (branch_id) REFERENCES branches(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS form_supply_request_items (
                    id                 INTEGER PRIMARY KEY,
                    request_id         INTEGER NOT NULL,
                    form_type_id       INTEGER NOT NULL,
                    quantity           INTEGER NOT NULL DEFAULT 1,
                    item_status        TEXT NOT NULL DEFAULT 'pending',
                    item_reject_reason TEXT NOT NULL DEFAULT '',
                    FOREIGN KEY (request_id)   REFERENCES form_supply_requests(id),
                    FOREIGN KEY (form_type_id) REFERENCES form_types(id)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS catalog_settings (
                    id           INTEGER PRIMARY KEY,
                    title        TEXT DEFAULT '',
                    period_start TEXT NOT NULL,
                    period_end   TEXT NOT NULL,
                    is_enabled   INTEGER DEFAULT 1,
                    created_by   TEXT NOT NULL,
                    updated_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    eligible_branch_ids TEXT NOT NULL DEFAULT ''
                )
            ''')
            # 기존 DB 마이그레이션 — 컬럼 추가
            for _alter in [
                "ALTER TABLE transfer_requests ADD COLUMN notify_email TEXT DEFAULT ''",
                "ALTER TABLE branches ADD COLUMN email TEXT DEFAULT ''",
            ]:
                try:
                    conn.execute(_alter)
                    conn.commit()
                except Exception:
                    pass
        else:
            # 기존 DB 여부 확인 — 존재하면 무거운 CREATE TABLE DDL 건너뜀 (cold start 단축)
            _r = conn.execute("SELECT to_regclass('public.users') AS t").fetchone()
            if not (_r and _r['t']):
                # 첫 배포만: 테이블 전체 생성 (1 round trip)
                conn.execute('''
                CREATE TABLE IF NOT EXISTS branches (
                    id   SERIAL PRIMARY KEY,
                    code TEXT NOT NULL UNIQUE,
                    name TEXT NOT NULL,
                    type TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS form_types (
                    id            SERIAL PRIMARY KEY,
                    name          TEXT NOT NULL UNIQUE,
                    unit          TEXT NOT NULL,
                    unit_detail   TEXT,
                    unit_price    INTEGER DEFAULT 0,
                    min_threshold INTEGER DEFAULT 2,
                    sort_order    INTEGER NOT NULL DEFAULT 999,
                    is_active     BOOLEAN NOT NULL DEFAULT TRUE,
                    memo          TEXT NOT NULL DEFAULT '',
                    request_hidden BOOLEAN NOT NULL DEFAULT FALSE
                );
                CREATE TABLE IF NOT EXISTS inventory (
                    id            SERIAL PRIMARY KEY,
                    branch_id     INTEGER NOT NULL,
                    form_type_id  INTEGER NOT NULL,
                    quantity      INTEGER DEFAULT 0,
                    last_updated  TIMESTAMP DEFAULT NOW(),
                    FOREIGN KEY (branch_id)    REFERENCES branches(id),
                    FOREIGN KEY (form_type_id) REFERENCES form_types(id),
                    UNIQUE(branch_id, form_type_id)
                );
                CREATE TABLE IF NOT EXISTS transactions (
                    id               SERIAL PRIMARY KEY,
                    type             TEXT NOT NULL,
                    form_type_id     INTEGER NOT NULL,
                    from_branch_id   INTEGER,
                    to_branch_id     INTEGER,
                    quantity         INTEGER NOT NULL,
                    notes            TEXT,
                    created_by       TEXT,
                    created_at       TIMESTAMP DEFAULT NOW(),
                    period_month     TEXT,
                    transaction_date DATE DEFAULT CURRENT_DATE,
                    FOREIGN KEY (form_type_id)   REFERENCES form_types(id),
                    FOREIGN KEY (from_branch_id) REFERENCES branches(id),
                    FOREIGN KEY (to_branch_id)   REFERENCES branches(id)
                );
                CREATE TABLE IF NOT EXISTS users (
                    id        SERIAL PRIMARY KEY,
                    username  TEXT NOT NULL UNIQUE,
                    password  TEXT NOT NULL,
                    branch_id INTEGER,
                    role      TEXT DEFAULT 'staff',
                    FOREIGN KEY (branch_id) REFERENCES branches(id)
                );
                CREATE TABLE IF NOT EXISTS transfer_requests (
                    id              SERIAL PRIMARY KEY,
                    from_branch_id  INTEGER NOT NULL,
                    to_branch_id    INTEGER NOT NULL,
                    form_type_id    INTEGER NOT NULL,
                    quantity        INTEGER NOT NULL,
                    notes           TEXT,
                    status          TEXT DEFAULT 'PENDING',
                    reject_reason   TEXT,
                    requested_by    TEXT NOT NULL,
                    approved_by     TEXT,
                    created_at      TIMESTAMP DEFAULT NOW(),
                    updated_at      TIMESTAMP DEFAULT NOW(),
                    FOREIGN KEY (from_branch_id) REFERENCES branches(id),
                    FOREIGN KEY (to_branch_id)   REFERENCES branches(id),
                    FOREIGN KEY (form_type_id)   REFERENCES form_types(id)
                );
                CREATE TABLE IF NOT EXISTS notifications (
                    id                  SERIAL PRIMARY KEY,
                    branch_id           INTEGER NOT NULL,
                    message             TEXT NOT NULL,
                    transfer_request_id INTEGER,
                    is_read             INTEGER DEFAULT 0,
                    created_at          TIMESTAMP DEFAULT NOW(),
                    FOREIGN KEY (branch_id) REFERENCES branches(id)
                );
                CREATE TABLE IF NOT EXISTS flight_schedule (
                    id           SERIAL PRIMARY KEY,
                    branch_id    INTEGER NOT NULL REFERENCES branches(id),
                    year_month   TEXT NOT NULL,
                    flight_count INTEGER NOT NULL DEFAULT 0,
                    updated_at   TIMESTAMP DEFAULT NOW(),
                    UNIQUE(branch_id, year_month)
                );
                CREATE TABLE IF NOT EXISTS catalog_branch_items (
                    id         SERIAL PRIMARY KEY,
                    branch_id  INTEGER NOT NULL REFERENCES branches(id),
                    item_code  TEXT NOT NULL,
                    quantity   INTEGER DEFAULT 1,
                    updated_at TIMESTAMP DEFAULT NOW(),
                    UNIQUE(branch_id, item_code)
                );
                CREATE TABLE IF NOT EXISTS catalog_defs (
                    code       TEXT PRIMARY KEY,
                    img        TEXT NOT NULL,
                    name       TEXT NOT NULL,
                    cat        TEXT NOT NULL,
                    sub_desc   TEXT NOT NULL DEFAULT '',
                    sort_order INTEGER NOT NULL DEFAULT 0
                );
                CREATE TABLE IF NOT EXISTS catalog_requests (
                    id            SERIAL PRIMARY KEY,
                    branch_id     INTEGER NOT NULL REFERENCES branches(id),
                    status        TEXT NOT NULL DEFAULT 'draft',
                    notes         TEXT DEFAULT '',
                    reject_reason TEXT DEFAULT '',
                    created_at    TIMESTAMP DEFAULT NOW(),
                    updated_at    TIMESTAMP DEFAULT NOW()
                );
                CREATE TABLE IF NOT EXISTS catalog_request_items (
                    id              SERIAL PRIMARY KEY,
                    request_id      INTEGER NOT NULL REFERENCES catalog_requests(id),
                    item_code       TEXT NOT NULL,
                    quantity        INTEGER DEFAULT 1,
                    custom_img_data TEXT DEFAULT '',
                    custom_text     TEXT DEFAULT '',
                    UNIQUE(request_id, item_code)
                );
                CREATE TABLE IF NOT EXISTS form_supply_settings (
                    id           SERIAL PRIMARY KEY,
                    period_start TEXT NOT NULL,
                    period_end   TEXT NOT NULL,
                    is_enabled   INTEGER DEFAULT 1,
                    created_by   TEXT NOT NULL,
                    updated_at   TIMESTAMP DEFAULT NOW(),
                    eligible_branch_ids TEXT NOT NULL DEFAULT ''
                );
                CREATE TABLE IF NOT EXISTS form_supply_requests (
                    id            SERIAL PRIMARY KEY,
                    branch_id     INTEGER NOT NULL REFERENCES branches(id),
                    status        TEXT DEFAULT 'pending',
                    notes         TEXT DEFAULT '',
                    reject_reason TEXT DEFAULT '',
                    requested_by  TEXT NOT NULL,
                    processed_by  TEXT DEFAULT '',
                    processed_at  TIMESTAMP,
                    created_at    TIMESTAMP DEFAULT NOW(),
                    updated_at    TIMESTAMP DEFAULT NOW()
                );
                CREATE TABLE IF NOT EXISTS form_supply_request_items (
                    id                 SERIAL PRIMARY KEY,
                    request_id         INTEGER NOT NULL REFERENCES form_supply_requests(id),
                    form_type_id       INTEGER NOT NULL REFERENCES form_types(id),
                    quantity           INTEGER NOT NULL DEFAULT 1,
                    item_status        TEXT NOT NULL DEFAULT 'pending',
                    item_reject_reason TEXT NOT NULL DEFAULT ''
                );
                CREATE TABLE IF NOT EXISTS catalog_settings (
                    id           SERIAL PRIMARY KEY,
                    title        TEXT DEFAULT '',
                    period_start TEXT NOT NULL,
                    period_end   TEXT NOT NULL,
                    is_enabled   INTEGER DEFAULT 1,
                    created_by   TEXT NOT NULL,
                    updated_at   TIMESTAMP DEFAULT NOW(),
                    eligible_branch_ids TEXT NOT NULL DEFAULT ''
                );
            ''')
            # 콜드스타트마다 실행: 멱등 컬럼 마이그레이션 (IF NOT EXISTS — 빠름)
            _sqlite_migrations = [
                ('transfer_requests', 'notify_email', "ALTER TABLE transfer_requests ADD COLUMN notify_email TEXT DEFAULT ''"),
                ('branches', 'email', "ALTER TABLE branches ADD COLUMN email TEXT DEFAULT ''"),
                ('users', 'failed_attempts', "ALTER TABLE users ADD COLUMN failed_attempts INTEGER NOT NULL DEFAULT 0"),
                ('users', 'locked_until', "ALTER TABLE users ADD COLUMN locked_until TIMESTAMP"),
                ('users', 'last_login_at', "ALTER TABLE users ADD COLUMN last_login_at TIMESTAMP"),
                ('users', 'password_changed_at', "ALTER TABLE users ADD COLUMN password_changed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP"),
            ]
            for _tbl, _col, _sql in _sqlite_migrations:
                try:
                    cols = [r[1] for r in conn.execute(f'PRAGMA table_info({_tbl})').fetchall()]
                    if _col not in cols:
                        conn.execute(_sql)
                    conn.commit()
                except Exception:
                    pass

            # 1회성 데이터 마이그레이션 추적 테이블
            conn.execute('''
                CREATE TABLE IF NOT EXISTS _migrations (
                    name TEXT PRIMARY KEY,
                    applied_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            conn.commit()

            # 기존 계정 전체 초기 비밀번호 강제 변경 적용
            _mig_done = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('null_initial_passwords',)
            ).fetchone()
            if not _mig_done:
                conn.execute('UPDATE users SET password_changed_at=NULL')
                conn.execute(
                    "INSERT INTO _migrations (name) VALUES (%s)", ('null_initial_passwords',)
                )
                conn.commit()

            _mig_clear = conn.execute(
                "SELECT name FROM _migrations WHERE name=%s", ('clear_test_data',)
            ).fetchone()
            if not _mig_clear:
                for _tbl in [
                    'form_supply_request_items', 'form_supply_requests',
                    'catalog_request_items', 'catalog_requests',
                    'transfer_requests', 'transactions',
                    'inventory', 'notifications', 'access_logs', 'flight_schedule',
                ]:
                    try:
                        conn.execute(f'DELETE FROM {_tbl}')
                    except Exception:
                        pass
                conn.execute("INSERT INTO _migrations (name) VALUES (%s)", ('clear_test_data',))
                conn.commit()

        already_seeded = conn.execute('SELECT COUNT(*) AS cnt FROM branches').fetchone()['cnt'] > 0

        if not already_seeded:
            branches = [
                ('GMP', '김포', 'DOM'), ('CJU', '제주', 'DOM'), ('CJJ', '청주', 'DOM'),
                ('PUS', '부산', 'DOM'), ('TSA', '송산', 'INTL'), ('KMJ', '구마모토', 'INTL'),
                ('서울역', '서울역', 'DOM'), ('광명역', '광명역', 'DOM'), ('이지드랍', '이지드랍', 'DOM'),
                ('ICN', '인천', 'DOM'), ('TPE', '타오위안', 'INTL'), ('NRT', '나리타', 'INTL'),
                ('KIX', '간사이', 'INTL'), ('FUK', '후쿠오카', 'INTL'), ('CTS', '삿포로', 'INTL'),
                ('OKA', '오키나와', 'INTL'), ('TKS', '도쿠시마', 'INTL'), ('BKK', '방콕', 'INTL'),
                ('CNX', '치앙마이', 'INTL'), ('DAD', '다낭', 'INTL'), ('CXR', '나트랑', 'INTL'),
                ('PQC', '푸꾸옥', 'INTL'), ('MDC', '마나도', 'INTL'), ('PVG', '상하이', 'INTL'),
                ('YNJ', '연길', 'INTL'), ('CGO', '정저우', 'INTL'), ('YNT', '옌타이', 'INTL'),
                ('HKG', '홍콩', 'INTL'), ('ALA', '알마티', 'INTL'),
                ('KOJ', '가고시마', 'INTL'), ('HGH', '항저우', 'INTL'), ('XMN', '샤먼', 'INTL'),
                ('TAE', '대구', 'DOM'),
                ('CARGO', '화물파트', 'CARGO'),
            ]
            for code, name, btype in branches:
                conn.execute(
                    'INSERT INTO branches (code, name, type) VALUES (%s,%s,%s) ON CONFLICT(code) DO NOTHING',
                    (code, name, btype)
                )

            form_types = [
                ('DOM BOARDING PASS (롤)',                                         'BOX', '50롤',     60000, 3,  1),
                ('INTL BOARDING PASS(QR)',                                         'BOX', '5,000장', 175000, 3,  2),
                ('INTL BOARDING PASS(QR, ICN)',                                    'BOX', '5,000장', 175000, 2,  3),
                ('AUTO BAG TAG',                                                   'BOX', '10롤',    118000, 5,  4),
                ('BAG TIPS',                                                       'BOX', '5,000장',  50000, 3,  5),
                ('BAG TIPS (SNOOPY, DOM)',                                         'BOX', '5,000장',  57000, 2,  6),
                ('MANUAL BAG TAG',                                                 'BOX', '5,000장', 180000, 2,  7),
                ('Carry on Bag TAG (INTL)',                                        'BOX', '5,000장', 145000, 2,  8),
                ('SRI 봉투(大)',                                                   'BOX', '500장',   330000, 1,  9),
                ('CO-MAIL 봉투(NEW)',                                              'BOX', '200장',   160000, 1, 10),
                ('유상비닐(小/PPS)',                                               '포대', '100개',  110000, 2, 11),
                ('유상비닐(大/PPL)',                                               '포대', '100개',  130000, 2, 12),
                ('BOX TAPE',                                                       'BOX', '50개',     55000, 3, 13),
                ('PREMIUM TAG(D/S)',                                               'BOX', '5,000장',  80000, 2, 14),
                ('PREMIUM TAG(D/S, SNOOPY, DOM)',                                  'BOX', '5,000장',  80000, 2, 15),
                ('FRAGILE TAG(NEW)',                                               'BOX', '5,000장',  80000, 2, 16),
                ('FRAGILE TAG(NEW, SNOOPY, DOM)',                                  'BOX', '5,000장',  80000, 2, 17),
                ('HEAVY TAG',                                                      'BOX', '5,000장',  80000, 2, 18),
                ('HEAVY TAG(SNOOPY, DOM)',                                         'BOX', '5,000장',  80000, 2, 19),
                ('GTOG TAG',                                                       'BOX', '5,000장',  80000, 2, 20),
                ('Exit-Seat Sticker',                                              'BOX', '20,000장', 110000, 1, 18),
                ('COB LABEL',                                                      'BOX', '5,000장',  80000, 1, 19),
                ('UP SIDE LABEL',                                                  'BOX', '5,000장',  80000, 1, 20),
                ('WCHR Battery LABEL',                                             'BOX', '5,000장',  80000, 1, 21),
                ('CORROSIVE LABEL',                                                'BOX', '5,000장',  80000, 1, 22),
                ('Dry Ice LABEL',                                                  'BOX', '5,000장',  80000, 1, 23),
                ('한국 입국신고서 (ENG/CNA)',                                      'BOX', '5,000장', 150000, 1, 24),
                ('제주 E/D카드',                                                   'BOX', '5,000장', 150000, 1, 25),
                ('한국 세관신고서 (ENG/CNA)',                                      'BOX', '5,000장', 150000, 1, 26),
                ('한국 세관신고서 (ENG/JPN)',                                      'BOX', '5,000장', 150000, 1, 27),
                ('서약서 (DECLARATION OF INDEMNITY)',                              '권',  '100조',    8500, 3, 28),
                ('합의서 (Release And Indemnity Letter)',                           '권',  '100조',    8500, 2, 29),
                ('반려동물 서약서 (DECLARATION OF INDEMNITY,PET)',                 '권',  '100조',   10000, 2, 30),
                ('악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)',      '권',  '100조',   10000, 1, 31),
                ('보호자 서약서 (DECLARATION OF PARENT GUARDIAN)',                 '권',  '100조',    8500, 1, 32),
                ('총기인수인계서 (Firearm handover form)',                          '권',  '100조',   10000, 1, 33),
                ('PIR',                                                            '권',  '100조',   10000, 2, 34),
                ('SHR',                                                            '권',  '100조',   14000, 1, 35),
                ('NOTOC',                                                          '권',  '100조',   10000, 1, 36),
                ('BAG(BINGO) CHART (양면)',                                        '권',  '100조',    3200, 5, 37),
                # 비활성 항목 (데이터 보존용)
                ('TRANSFER TAG',                                                   'BOX', '5,000장',  80000, 1, 999),
                ('AOC LABEL',                                                      'BOX', '5,000장',  80000, 1, 999),
                ('POB LABEL',                                                      'BOX', '5,000장',  80000, 1, 999),
            ]
            for name, unit, ud, price, thr, sort_order in form_types:
                conn.execute(
                    'INSERT INTO form_types (name, unit, unit_detail, unit_price, min_threshold, sort_order) '
                    'VALUES (%s,%s,%s,%s,%s,%s) ON CONFLICT(name) DO UPDATE SET sort_order=EXCLUDED.sort_order',
                    (name, unit, ud, price, thr, sort_order)
                )
        else:
            conn.execute("UPDATE branches SET type='DOM' WHERE code='ICN' AND type != 'DOM'")
            conn.execute("UPDATE branches SET name='타오위안' WHERE code='TPE' AND name='타이페이'")

        # 지점 이메일 시드 — email이 비어있는 지점에만 적용 (수동 설정 보호)
        ph = '%s' if not USE_SQLITE else '?'
        for _code, _email in _BRANCH_EMAIL_SEEDS.items():
            conn.execute(
                f"UPDATE branches SET email={ph} WHERE code={ph} AND (email IS NULL OR email='')",
                (_email, _code)
            )

        admin_user = conn.execute("SELECT id, password FROM users WHERE username='admin'").fetchone()
        if admin_user is None:
            conn.execute(
                'INSERT INTO users (username, password, branch_id, role) VALUES (%s,%s,NULL,%s)',
                ('admin', hash_pw('admin1234'), 'admin')
            )
        else:
            conn.execute(
                "UPDATE users SET password=%s, role='admin' WHERE username='admin'",
                (hash_pw('admin1234'),)
            )

        staff_pw = hash_pw('staff1234')
        conn.execute(
            "INSERT OR IGNORE INTO users (username, password, branch_id, role) "
            "SELECT %s, %s, id, 'staff' FROM branches WHERE code='GMP'",
            ('gmp', staff_pw)
        )
        conn.execute(
            "INSERT OR IGNORE INTO users (username, password, branch_id, role) "
            "SELECT %s, %s, id, 'staff' FROM branches WHERE code='ICN'",
            ('icn', staff_pw)
        )
        conn.commit()

        if USE_SQLITE:
            try:
                _ensure_trs_tables(conn, pg=False)
                _ensure_trs_plan_tables(conn, pg=False)
                _ensure_catalog_prices(conn)
                _trs_fold_common_settings(conn)
                _trs_items_unify(conn, pg=False)
                conn.commit()
            except Exception as _te:
                print(f'[init_db/trs/sqlite] {_te}')
                try:
                    conn.rollback()
                except Exception:
                    pass

        # catalog_defs 시딩 (SQLite — DO UPDATE로 코드 변경사항 반영)
        if USE_SQLITE:
            try:
                _seed_catalog_defs(conn)
                conn.commit()
            except Exception as _se:
                print(f'[init_db/seed/sqlite] {_se}')
                try:
                    conn.rollback()
                except Exception:
                    pass

        if USE_SQLITE:
            try:
                cols = [r[1] for r in conn.execute('PRAGMA table_info(transactions)').fetchall()]
                if 'period_month' not in cols:
                    conn.execute('ALTER TABLE transactions ADD COLUMN period_month TEXT')
                    conn.execute(
                        "UPDATE transactions SET period_month = strftime('%Y-%m', created_at) WHERE type='OUT'"
                    )
                if 'transaction_date' not in cols:
                    conn.execute('ALTER TABLE transactions ADD COLUMN transaction_date TEXT')
                    conn.execute("UPDATE transactions SET transaction_date = date(created_at)")
                cat_cols = [r[1] for r in conn.execute('PRAGMA table_info(catalog_defs)').fetchall()]
                if 'img_data' not in cat_cols:
                    conn.execute("ALTER TABLE catalog_defs ADD COLUMN img_data TEXT NOT NULL DEFAULT ''")
                if 'user_deleted' not in cat_cols:
                    conn.execute("ALTER TABLE catalog_defs ADD COLUMN user_deleted INTEGER NOT NULL DEFAULT 0")
                fsr_cols = [r[1] for r in conn.execute('PRAGMA table_info(form_supply_requests)').fetchall()]
                if 'approve_reason' not in fsr_cols:
                    conn.execute("ALTER TABLE form_supply_requests ADD COLUMN approve_reason TEXT NOT NULL DEFAULT ''")
                if 'period_title' not in fsr_cols:
                    conn.execute("ALTER TABLE form_supply_requests ADD COLUMN period_title TEXT NOT NULL DEFAULT ''")
                fss_cols = [r[1] for r in conn.execute('PRAGMA table_info(form_supply_settings)').fetchall()]
                if 'title' not in fss_cols:
                    conn.execute("ALTER TABLE form_supply_settings ADD COLUMN title TEXT NOT NULL DEFAULT ''")
                ft_cols = [r[1] for r in conn.execute('PRAGMA table_info(form_types)').fetchall()]
                if 'sort_order' not in ft_cols:
                    conn.execute("ALTER TABLE form_types ADD COLUMN sort_order INTEGER NOT NULL DEFAULT 999")
                if 'is_active' not in ft_cols:
                    conn.execute("ALTER TABLE form_types ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")
                if 'memo' not in ft_cols:
                    conn.execute("ALTER TABLE form_types ADD COLUMN memo TEXT NOT NULL DEFAULT ''")
                if 'request_hidden' not in ft_cols:
                    conn.execute("ALTER TABLE form_types ADD COLUMN request_hidden INTEGER NOT NULL DEFAULT 0")
                    # 기존에 신청 화면에서만 이름으로 숨겨오던 항목들을 컬럼 기반으로 이전
                    for _rh_name in (
                        '악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)',
                        '보호자 서약서 (DECLARATION OF PARENT GUARDIAN)',
                        '총기인수인계서 (Firearm handover form)',
                        'NOTOC',
                    ):
                        conn.execute('UPDATE form_types SET request_hidden=1 WHERE name=?', (_rh_name,))
                inv_cols = [r[1] for r in conn.execute('PRAGMA table_info(inventory)').fetchall()]
                if 'min_threshold' not in inv_cols:
                    conn.execute("ALTER TABLE inventory ADD COLUMN min_threshold INTEGER NOT NULL DEFAULT 2")
                    conn.execute(
                        "UPDATE inventory SET min_threshold = (SELECT min_threshold FROM form_types WHERE form_types.id = inventory.form_type_id) "
                        "WHERE min_threshold IS NULL OR min_threshold = 2"
                    )
                # 이름 변경 마이그레이션
                _form_renames = [
                    ('비상구열 스티커',          'Exit-Seat Sticker'),
                    ('휠체어 배터리 분리 L/B',   'WCHR Battery LABEL'),
                    ('서약서',                   '서약서 (DECLARATION OF INDEMNITY)'),
                    ('합의서',                   '합의서 (Release And Indemnity Letter)'),
                    ('반려동물 서약서',           '반려동물 서약서 (DECLARATION OF INDEMNITY,PET)'),
                    ('악기서약서',               '악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)'),
                    ('보호자 서약서',             '보호자 서약서 (DECLARATION OF PARENT GUARDIAN)'),
                    ('총기인수인계서',             '총기인수인계서 (Firearm handover form)'),
                    ('BAG BINGO CHART(양면)',     'BAG(BINGO) CHART (양면)'),
                ]
                for old, new in _form_renames:
                    conn.execute('UPDATE form_types SET name=? WHERE name=?', (new, old))
                # SNOOPY(DOM) 파생 양식 추가 — 기존 항목 바로 뒤에 삽입
                for _base_name, _new_name in [
                    ('PREMIUM TAG(D/S)', 'PREMIUM TAG(D/S, SNOOPY, DOM)'),
                    ('FRAGILE TAG(NEW)', 'FRAGILE TAG(NEW, SNOOPY, DOM)'),
                    ('HEAVY TAG',        'HEAVY TAG(SNOOPY, DOM)'),
                ]:
                    _base = conn.execute(
                        'SELECT unit, unit_detail, unit_price, min_threshold, sort_order '
                        'FROM form_types WHERE name=?', (_base_name,)
                    ).fetchone()
                    _exists = conn.execute(
                        'SELECT 1 FROM form_types WHERE name=?', (_new_name,)
                    ).fetchone()
                    if _base and not _exists:
                        conn.execute(
                            'UPDATE form_types SET sort_order = sort_order + 1 WHERE sort_order > ?',
                            (_base['sort_order'],)
                        )
                        conn.execute(
                            'INSERT INTO form_types '
                            '(name, unit, unit_detail, unit_price, min_threshold, sort_order, is_active) '
                            'VALUES (?,?,?,?,?,?,1)',
                            (_new_name, _base['unit'], _base['unit_detail'], _base['unit_price'],
                             _base['min_threshold'], _base['sort_order'] + 1)
                        )
                _form_orders = [
                    ('DOM BOARDING PASS (롤)', 1), ('INTL BOARDING PASS(QR)', 2),
                    ('INTL BOARDING PASS(QR, ICN)', 3), ('AUTO BAG TAG', 4),
                    ('BAG TIPS', 5), ('BAG TIPS (SNOOPY, DOM)', 6),
                    ('MANUAL BAG TAG', 7), ('Carry on Bag TAG (INTL)', 8),
                    ('SRI 봉투(大)', 9), ('CO-MAIL 봉투(NEW)', 10),
                    ('유상비닐(小/PPS)', 11), ('유상비닐(大/PPL)', 12),
                    ('BOX TAPE', 13), ('PREMIUM TAG(D/S)', 14),
                    ('PREMIUM TAG(D/S, SNOOPY, DOM)', 15), ('FRAGILE TAG(NEW)', 16),
                    ('FRAGILE TAG(NEW, SNOOPY, DOM)', 17), ('HEAVY TAG', 18),
                    ('HEAVY TAG(SNOOPY, DOM)', 19), ('GTOG TAG', 20),
                    ('TRANSFER TAG', 21),
                    ('Exit-Seat Sticker', 22),
                    ('AOC LABEL', 23), ('POB LABEL', 24),
                    ('COB LABEL', 25), ('UP SIDE LABEL', 26),
                    ('WCHR Battery LABEL', 27), ('CORROSIVE LABEL', 28),
                    ('Dry Ice LABEL', 29), ('한국 입국신고서 (ENG/CNA)', 30),
                    ('제주 E/D카드', 31), ('한국 세관신고서 (ENG/CNA)', 32),
                    ('한국 세관신고서 (ENG/JPN)', 33),
                    ('서약서 (DECLARATION OF INDEMNITY)', 34),
                    ('합의서 (Release And Indemnity Letter)', 35),
                    ('반려동물 서약서 (DECLARATION OF INDEMNITY,PET)', 36),
                    ('악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)', 37),
                    ('보호자 서약서 (DECLARATION OF PARENT GUARDIAN)', 38),
                    ('총기인수인계서 (Firearm handover form)', 39),
                    ('PIR', 40), ('SHR', 41), ('NOTOC', 42),
                    ('BAG(BINGO) CHART (양면)', 43),
                ]
                for name, order in _form_orders:
                    conn.execute('UPDATE form_types SET sort_order=? WHERE name=?', (order, name))
                for _reactivate in ('TRANSFER TAG', 'AOC LABEL', 'POB LABEL'):
                    conn.execute('UPDATE form_types SET is_active=1 WHERE name=?', (_reactivate,))
                conn.commit()
            except Exception as _e:
                print(f'[init_db/sqlite_migration] {_e}')
                try:
                    conn.rollback()
                except Exception:
                    pass
        else:
            conn.execute('''
                DO $$
                BEGIN
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='transactions' AND column_name='period_month'
                    ) THEN
                        ALTER TABLE transactions ADD COLUMN period_month TEXT;
                        UPDATE transactions
                           SET period_month = TO_CHAR(created_at, 'YYYY-MM')
                         WHERE type = 'OUT';
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='transactions' AND column_name='transaction_date'
                    ) THEN
                        ALTER TABLE transactions ADD COLUMN transaction_date DATE DEFAULT CURRENT_DATE;
                        UPDATE transactions SET transaction_date = created_at::date;
                    END IF;
                    CREATE INDEX IF NOT EXISTS idx_inventory_branch    ON inventory(branch_id);
                    CREATE INDEX IF NOT EXISTS idx_inventory_form      ON inventory(form_type_id);
                    CREATE INDEX IF NOT EXISTS idx_tx_created_at       ON transactions(created_at);
                    CREATE INDEX IF NOT EXISTS idx_tx_from_branch      ON transactions(from_branch_id);
                    CREATE INDEX IF NOT EXISTS idx_tx_to_branch        ON transactions(to_branch_id);
                    CREATE INDEX IF NOT EXISTS idx_tx_period_month     ON transactions(period_month);
                    CREATE INDEX IF NOT EXISTS idx_tx_transaction_date ON transactions(transaction_date);
                    -- flight_schedule
                    CREATE TABLE IF NOT EXISTS flight_schedule (
                        id           SERIAL PRIMARY KEY,
                        branch_id    INTEGER NOT NULL REFERENCES branches(id),
                        year_month   TEXT NOT NULL,
                        flight_count INTEGER NOT NULL DEFAULT 0,
                        updated_at   TIMESTAMP DEFAULT NOW(),
                        UNIQUE(branch_id, year_month)
                    );
                    -- catalog_branch_items
                    CREATE TABLE IF NOT EXISTS catalog_branch_items (
                        id         SERIAL PRIMARY KEY,
                        branch_id  INTEGER NOT NULL REFERENCES branches(id),
                        item_code  TEXT NOT NULL,
                        quantity   INTEGER DEFAULT 1,
                        updated_at TIMESTAMP DEFAULT NOW(),
                        UNIQUE(branch_id, item_code)
                    );
                    CREATE TABLE IF NOT EXISTS catalog_defs (
                        code       TEXT PRIMARY KEY,
                        img        TEXT NOT NULL,
                        name       TEXT NOT NULL,
                        cat        TEXT NOT NULL,
                        sub_desc   TEXT NOT NULL DEFAULT '',
                        sort_order INTEGER NOT NULL DEFAULT 0,
                        img_data   TEXT NOT NULL DEFAULT ''
                    );
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='catalog_defs' AND column_name='img_data'
                    ) THEN
                        ALTER TABLE catalog_defs ADD COLUMN img_data TEXT NOT NULL DEFAULT '';
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='catalog_defs' AND column_name='user_deleted'
                    ) THEN
                        ALTER TABLE catalog_defs ADD COLUMN user_deleted BOOLEAN NOT NULL DEFAULT FALSE;
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='form_types' AND column_name='sort_order'
                    ) THEN
                        ALTER TABLE form_types ADD COLUMN sort_order INTEGER NOT NULL DEFAULT 999;
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='form_types' AND column_name='is_active'
                    ) THEN
                        ALTER TABLE form_types ADD COLUMN is_active BOOLEAN NOT NULL DEFAULT TRUE;
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='form_types' AND column_name='memo'
                    ) THEN
                        ALTER TABLE form_types ADD COLUMN memo TEXT NOT NULL DEFAULT '';
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='form_supply_requests' AND column_name='approve_reason'
                    ) THEN
                        ALTER TABLE form_supply_requests ADD COLUMN approve_reason TEXT NOT NULL DEFAULT '';
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='form_supply_requests' AND column_name='period_title'
                    ) THEN
                        ALTER TABLE form_supply_requests ADD COLUMN period_title TEXT NOT NULL DEFAULT '';
                    END IF;
                    IF NOT EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name='form_supply_settings' AND column_name='title'
                    ) THEN
                        ALTER TABLE form_supply_settings ADD COLUMN title TEXT NOT NULL DEFAULT '';
                    END IF;
                END $$
            ''')
            # DO $$ 블록 외부에서 개별 실행 — IF NOT EXISTS 지원으로 멱등성 보장
            for _tbl, _col, _sql in [
                ('form_supply_settings', 'title', "ALTER TABLE form_supply_settings ADD COLUMN title TEXT NOT NULL DEFAULT ''"),
                ('form_supply_requests', 'period_title', "ALTER TABLE form_supply_requests ADD COLUMN period_title TEXT NOT NULL DEFAULT ''"),
                ('form_supply_requests', 'approve_reason', "ALTER TABLE form_supply_requests ADD COLUMN approve_reason TEXT NOT NULL DEFAULT ''"),
            ]:
                try:
                    cols = [r[1] for r in conn.execute(f'PRAGMA table_info({_tbl})').fetchall()]
                    if _col not in cols:
                        conn.execute(_sql)
                except Exception:
                    pass
            # form_types 이름 변경 + sort_order + 비활성 마이그레이션 (PostgreSQL)
            _form_renames = [
                ('비상구열 스티커',          'Exit-Seat Sticker'),
                ('휠체어 배터리 분리 L/B',   'WCHR Battery LABEL'),
                ('서약서',                   '서약서 (DECLARATION OF INDEMNITY)'),
                ('합의서',                   '합의서 (Release And Indemnity Letter)'),
                ('반려동물 서약서',           '반려동물 서약서 (DECLARATION OF INDEMNITY,PET)'),
                ('악기서약서',               '악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)'),
                ('보호자 서약서',             '보호자 서약서 (DECLARATION OF PARENT GUARDIAN)'),
                ('총기인수인계서',             '총기인수인계서 (Firearm handover form)'),
                ('BAG BINGO CHART(양면)',     'BAG(BINGO) CHART (양면)'),
            ]
            for old, new in _form_renames:
                conn.execute('UPDATE form_types SET name=%s WHERE name=%s', (new, old))
            _form_orders = [
                ('DOM BOARDING PASS (롤)', 1), ('INTL BOARDING PASS(QR)', 2),
                ('INTL BOARDING PASS(QR, ICN)', 3), ('AUTO BAG TAG', 4),
                ('BAG TIPS', 5), ('BAG TIPS (SNOOPY, DOM)', 6),
                ('MANUAL BAG TAG', 7), ('Carry on Bag TAG (INTL)', 8),
                ('SRI 봉투(大)', 9), ('CO-MAIL 봉투(NEW)', 10),
                ('유상비닐(小/PPS)', 11), ('유상비닐(大/PPL)', 12),
                ('BOX TAPE', 13), ('PREMIUM TAG(D/S)', 14),
                ('PREMIUM TAG(D/S, SNOOPY, DOM)', 15), ('FRAGILE TAG(NEW)', 16),
                ('FRAGILE TAG(NEW, SNOOPY, DOM)', 17), ('HEAVY TAG', 18),
                ('HEAVY TAG(SNOOPY, DOM)', 19), ('GTOG TAG', 20),
                ('TRANSFER TAG', 21), ('Exit-Seat Sticker', 22),
                ('AOC LABEL', 23), ('POB LABEL', 24),
                ('COB LABEL', 25), ('UP SIDE LABEL', 26),
                ('WCHR Battery LABEL', 27), ('CORROSIVE LABEL', 28),
                ('Dry Ice LABEL', 29), ('한국 입국신고서 (ENG/CNA)', 30),
                ('제주 E/D카드', 28), ('한국 세관신고서 (ENG/CNA)', 29),
                ('한국 세관신고서 (ENG/JPN)', 30),
                ('서약서 (DECLARATION OF INDEMNITY)', 31),
                ('합의서 (Release And Indemnity Letter)', 32),
                ('반려동물 서약서 (DECLARATION OF INDEMNITY,PET)', 33),
                ('악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)', 34),
                ('보호자 서약서 (DECLARATION OF PARENT GUARDIAN)', 35),
                ('총기인수인계서 (Firearm handover form)', 36),
                ('PIR', 37), ('SHR', 38), ('NOTOC', 39),
                ('BAG(BINGO) CHART (양면)', 40),
            ]
            for name, order in _form_orders:
                conn.execute('UPDATE form_types SET sort_order=%s WHERE name=%s', (order, name))
            for _reactivate in ('TRANSFER TAG', 'AOC LABEL', 'POB LABEL'):
                conn.execute('UPDATE form_types SET is_active=TRUE WHERE name=%s', (_reactivate,))
            for _reactivate2 in (
                '악기 서약서 (DECLARATION OF INDEMNITY,Musical Instrument)',
                '보호자 서약서 (DECLARATION OF PARENT GUARDIAN)',
                '총기인수인계서 (Firearm handover form)',
                'NOTOC',
            ):
                conn.execute('UPDATE form_types SET is_active=TRUE WHERE name=%s', (_reactivate2,))
            # inventory.min_threshold 컬럼 추가 (지점별 최소기준)
            inv_cols = [r[1] for r in conn.execute('PRAGMA table_info(inventory)').fetchall()]
            if 'min_threshold' not in inv_cols:
                conn.execute("ALTER TABLE inventory ADD COLUMN min_threshold INTEGER DEFAULT 2")
            conn.execute('''
                UPDATE inventory SET min_threshold = (
                    SELECT ft.min_threshold
                    FROM form_types ft
                    WHERE ft.id = inventory.form_type_id
                )
                WHERE min_threshold IS NULL OR min_threshold = 2
            ''')
            # 신규 지점 추가 (이미 있으면 무시) — KOJ는 아래 KOR 병합에서 처리
            for _bc, _bn, _bt in [('HGH', '항저우', 'INTL'), ('XMN', '샤먼', 'INTL'), ('TAE', '대구', 'DOM')]:
                conn.execute(
                    'INSERT INTO branches (code, name, type) VALUES (%s,%s,%s) ON CONFLICT(code) DO NOTHING',
                    (_bc, _bn, _bt)
                )
            # KOR → KOJ 병합 마이그레이션
            # KOJ를 먼저 INSERT한 뒤 UPDATE하면 UNIQUE 충돌 — 경우별 처리
            _kor = conn.execute("SELECT id FROM branches WHERE code='KOR'").fetchone()
            _koj = conn.execute("SELECT id FROM branches WHERE code='KOJ'").fetchone()
            if _kor and _koj:
                # 둘 다 존재: KOR 참조를 KOJ로 이전 후 KOR 삭제
                _kor_id, _koj_id = _kor['id'], _koj['id']
                for _tbl, _col in [
                    ('form_supply_requests',    'branch_id'),
                    ('form_supply_branch_quotas','branch_id'),
                    ('notifications',           'branch_id'),
                    ('demand_forecasts',        'branch_id'),
                    ('cargo_requests',          'branch_id'),
                    ('catalog_items',           'branch_id'),
                    ('users',                   'branch_id'),
                ]:
                    try:
                        conn.execute(f'UPDATE {_tbl} SET {_col}=%s WHERE {_col}=%s', (_koj_id, _kor_id))
                    except Exception:
                        pass
                try:
                    conn.execute('UPDATE transfer_requests SET from_branch_id=%s WHERE from_branch_id=%s', (_koj_id, _kor_id))
                    conn.execute('UPDATE transfer_requests SET to_branch_id=%s WHERE to_branch_id=%s', (_koj_id, _kor_id))
                except Exception:
                    pass
                conn.execute('DELETE FROM branches WHERE id=%s', (_kor_id,))
            elif _kor and not _koj:
                # KOR만 존재: 코드 변경으로 충분
                conn.execute("UPDATE branches SET code='KOJ', name='가고시마' WHERE code='KOR'")
            elif not _kor and not _koj:
                # 둘 다 없으면 신규 삽입
                conn.execute(
                    'INSERT INTO branches (code, name, type) VALUES (%s,%s,%s) ON CONFLICT(code) DO NOTHING',
                    ('KOJ', '가고시마', 'INTL')
                )
        conn.commit()

        # transactions 취소 컬럼 추가 — 별도 블록으로 격리
        try:
            tx_cols = [r[1] for r in conn.execute('PRAGMA table_info(transactions)').fetchall()]
            if 'is_cancelled' not in tx_cols:
                conn.execute("ALTER TABLE transactions ADD COLUMN is_cancelled BOOLEAN DEFAULT FALSE")
            if 'cancelled_by' not in tx_cols:
                conn.execute("ALTER TABLE transactions ADD COLUMN cancelled_by TEXT")
            if 'cancelled_at' not in tx_cols:
                conn.execute("ALTER TABLE transactions ADD COLUMN cancelled_at TIMESTAMP")
            conn.commit()
        except Exception as _ce:
            print(f'[init_db/cancel_cols] {_ce}')
            try: conn.rollback()
            except: pass

        # catalog_defs 시딩 (DO UPDATE — 코드 변경사항 배포 시 자동 반영)
        # 별도 try/except: 시딩 실패가 전체 init_db를 막지 않도록
        try:
            _seed_catalog_defs(conn)
        except Exception as _se:
            print(f'[init_db/seed] {_se}')
            try:
                conn.rollback()
            except Exception:
                pass

    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    _DB_INITIALIZED = True


# ── i18n ──────────────────────────────────────────────────────────────────────

@app.context_processor
def inject_i18n():
    lang = session.get('lang', 'ko')
    return {'T': make_T(lang), 'cur_lang': lang, 'LANG_LABELS': LANG_LABELS, 'SUPPORTED_LANGS': SUPPORTED}

@app.route('/lang/<code>')
def set_lang(code):
    if code in SUPPORTED:
        session['lang'] = code
    return redirect(request.referrer or url_for('dashboard'))


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route('/ping')
def ping():
    """외부 keep-warm 서비스(UptimeRobot 등)가 5분마다 호출 — cold start 방지."""
    return 'ok', 200


@app.route('/')
def index():
    return redirect(url_for('dashboard') if 'user_id' in session else url_for('login'))


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        T = _get_T()
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        ip = _client_ip()
        conn = get_db()

        row = conn.execute(
            'SELECT u.*, b.name branch_name FROM users u LEFT JOIN branches b ON u.branch_id=b.id '
            'WHERE u.username=%s',
            (username,)
        ).fetchone()
        user = dict(row) if row else None

        # 잠금 확인
        if user and user.get('locked_until'):
            locked_until = _to_dt(user['locked_until'])
            if locked_until and datetime.now(timezone.utc) < locked_until:
                remaining = int((locked_until - datetime.now(timezone.utc)).total_seconds() / 60) + 1
                flash(T('flash.login_locked_remaining').format(remaining=remaining), 'danger')
                conn.close()
                return render_template('login.html')

        if user and verify_pw(password, user['password']):
            # 레거시 SHA256 → PBKDF2 자동 재해시
            if not user['password'].startswith('pbkdf2:') and not user['password'].startswith('scrypt:'):
                conn.execute('UPDATE users SET password=%s WHERE id=%s', (hash_pw(password), user['id']))

            conn.execute(
                'UPDATE users SET failed_attempts=0, locked_until=NULL, last_login_at=NOW() WHERE id=%s',
                (user['id'],)
            )
            conn.commit()

            # 접속 로그
            conn.execute(
                'INSERT INTO access_logs (user_id, username, action, ip_address, created_at) '
                'VALUES (%s, %s, %s, %s, NOW())',
                (user['id'], user['username'], '로그인', ip)
            )
            conn.commit()
            conn.close()

            # 세션 고정 방어: 기존 세션 데이터 완전 초기화 후 재발급
            now_ts = datetime.now(timezone.utc).timestamp()
            pwd_changed_at = _to_dt(user.get('password_changed_at'))
            # NULL = 초기 비밀번호 미변경 → 0으로 저장해 강제 변경 트리거
            pwd_changed_ts = pwd_changed_at.timestamp() if pwd_changed_at else 0

            session.clear()
            session.permanent = True
            session['_last_activity'] = now_ts
            session['_pwd_changed_at'] = pwd_changed_ts
            session.update(
                user_id=user['id'], username=user['username'],
                role=user['role'], branch_id=user['branch_id'],
                branch_name=user['branch_name']
            )
            return redirect(url_for('dashboard'))

        # 로그인 실패
        if user:
            new_attempts = (user.get('failed_attempts') or 0) + 1
            if new_attempts >= 5:
                conn.execute(
                    "UPDATE users SET failed_attempts=%s, locked_until=NOW() + INTERVAL '10 minutes' WHERE id=%s",
                    (new_attempts, user['id'])
                )
                flash(T('flash.login_locked_10min'), 'danger')
            else:
                conn.execute(
                    'UPDATE users SET failed_attempts=%s WHERE id=%s',
                    (new_attempts, user['id'])
                )
                flash(T('flash.login_invalid_attempts').format(attempts=new_attempts), 'danger')
            conn.execute(
                'INSERT INTO access_logs (user_id, username, action, ip_address, created_at) '
                'VALUES (%s, %s, %s, %s, NOW())',
                (user['id'], username, f'로그인실패({new_attempts}회)', ip)
            )
            conn.commit()
        else:
            flash(T('flash.login_invalid'), 'danger')

        conn.close()
    return render_template('login.html')


@app.route('/logout')
def logout():
    log_action('로그아웃')
    session.clear()
    return redirect(url_for('login'))


@app.route('/dashboard')
@login_required
def dashboard():
    conn = get_db()
    bid = session.get('branch_id')
    role = session.get('role')

    branch_cond = f'AND i.branch_id = {bid}' if role != 'admin' and bid else ''

    low_stock = conn.execute(f'''
        SELECT i.quantity, f.name form_name, i.min_threshold,
               b.name branch_name, b.code branch_code
        FROM inventory i
        JOIN form_types f ON i.form_type_id = f.id
        JOIN branches b ON i.branch_id = b.id
        WHERE i.quantity > 0 AND i.quantity <= i.min_threshold {branch_cond}
        ORDER BY i.quantity ASC LIMIT 20
    ''').fetchall()

    empty_stock = conn.execute(f'''
        SELECT f.name form_name, b.name branch_name, b.code branch_code
        FROM inventory i
        JOIN form_types f ON i.form_type_id = f.id
        JOIN branches b ON i.branch_id = b.id
        WHERE i.quantity = 0 {branch_cond}
        ORDER BY b.code, f.name LIMIT 20
    ''').fetchall()

    tx_cond = f'AND (t.from_branch_id={bid} OR t.to_branch_id={bid})' if role != 'admin' and bid else ''
    recent_tx = conn.execute(f'''
        SELECT t.*, f.name form_name,
               fb.name from_branch, tb.name to_branch
        FROM transactions t
        JOIN form_types f ON t.form_type_id = f.id
        LEFT JOIN branches fb ON t.from_branch_id = fb.id
        LEFT JOIN branches tb ON t.to_branch_id = tb.id
        WHERE COALESCE(t.is_cancelled, FALSE) = FALSE {tx_cond}
        ORDER BY t.created_at DESC LIMIT 10
    ''').fetchall()

    _s = conn.execute('''
        SELECT
            (SELECT COUNT(*) FROM branches)   AS branch_cnt,
            (SELECT COUNT(*) FROM form_types) AS form_cnt,
            (SELECT COUNT(*) FROM transactions WHERE transaction_date = CURRENT_DATE AND COALESCE(is_cancelled, FALSE) = FALSE) AS today_cnt
    ''').fetchone()
    stats = {
        'branches': _s['branch_cnt'],
        'forms':    _s['form_cnt'],
        'today_tx': _s['today_cnt'],
        'alerts':   len(low_stock) + len(empty_stock),
    }
    # 6개월 출고 트렌드 (차트용)
    import json as _json
    chart_data = {'labels': [], 'datasets': []}
    try:
        months = conn.execute('''
            SELECT TO_CHAR(CURRENT_DATE - INTERVAL '5 months', 'YYYY-MM') AS m0,
                   TO_CHAR(CURRENT_DATE - INTERVAL '4 months', 'YYYY-MM') AS m1,
                   TO_CHAR(CURRENT_DATE - INTERVAL '3 months', 'YYYY-MM') AS m2,
                   TO_CHAR(CURRENT_DATE - INTERVAL '2 months', 'YYYY-MM') AS m3,
                   TO_CHAR(CURRENT_DATE - INTERVAL '1 months', 'YYYY-MM') AS m4,
                   TO_CHAR(CURRENT_DATE, 'YYYY-MM') AS m5
        ''').fetchone()
        labels = [months[f'm{i}'] for i in range(6)]
        chart_cond = f'AND from_branch_id={bid}' if role != 'admin' and bid else ''
        rows_chart = conn.execute(f'''
            SELECT TO_CHAR(transaction_date, 'YYYY-MM') AS ym,
                   SUM(quantity) AS total
            FROM transactions
            WHERE type='OUT' AND COALESCE(is_cancelled, FALSE) = FALSE AND transaction_date >= CURRENT_DATE - INTERVAL '5 months' {chart_cond}
            GROUP BY ym ORDER BY ym
        ''').fetchall()
        monthly_map = {r['ym']: int(r['total']) for r in rows_chart}
        data_vals = [monthly_map.get(lb, 0) for lb in labels]
        chart_data = {'labels': labels, 'datasets': [{'label': '전체 출고량', 'data': data_vals}]}
    except Exception:
        pass
    conn.close()
    return render_template('dashboard.html', low_stock=low_stock, empty_stock=empty_stock,
                           recent_tx=recent_tx, stats=stats,
                           chart_data=_json.dumps(chart_data))


@app.route('/manual')
@login_required
def manual_page():
    return render_template('manual.html')


MANUAL_NAMES = {
    'kor': 'ZEGO MANUAL_KOR.pdf',
    'eng': 'ZEGO MANUAL_ENG.pdf',
    'jpn': 'ZEGO MANUAL_JPN.pdf',
    'chn': 'ZEGO MANUAL_CHN.pdf',
    'twn': 'ZEGO MANUAL_TWN.pdf',
}

@app.route('/manual/download/<lang>')
@login_required
def manual_download(lang):
    if lang not in MANUAL_NAMES:
        return 'Not found', 404
    import os as _os
    pdf_path = _os.path.join(_os.path.dirname(__file__), 'static', 'manuals', f'{lang}.pdf')
    from flask import send_file
    return send_file(pdf_path, as_attachment=True, download_name=MANUAL_NAMES[lang])


@app.route('/inventory')
@login_required
def inventory():
    conn = get_db()
    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    form_types = conn.execute('SELECT * FROM form_types WHERE is_active ORDER BY sort_order').fetchall()

    bf = request.args.get('branch_id', '')
    ff = request.args.get('form_type_id', '')

    conditions, params = ['1=1'], []
    if session.get('role') != 'admin' and session.get('branch_id'):
        conditions.append('i.branch_id=%s'); params.append(session['branch_id'])
    elif bf:
        conditions.append('i.branch_id=%s'); params.append(bf)
    if ff:
        conditions.append('i.form_type_id=%s'); params.append(ff)

    where_clause = " AND ".join(conditions)

    rows = conn.execute(f'''
        SELECT i.*, f.name form_name, f.unit, f.unit_detail, f.unit_price, i.min_threshold,
               b.name branch_name, b.code branch_code, b.type branch_type
        FROM inventory i
        JOIN form_types f ON i.form_type_id = f.id
        JOIN branches b ON i.branch_id = b.id
        WHERE {where_clause}
        ORDER BY b.type, b.code, f.name
    ''', params).fetchall()

    summary_rows = conn.execute(f'''
        SELECT f.id form_type_id,
               f.name form_name, f.unit, f.unit_detail, f.unit_price,
               MIN(i.min_threshold) min_threshold,
               SUM(i.quantity)              total_qty,
               COUNT(DISTINCT i.branch_id) branch_cnt,
               SUM(CASE WHEN i.quantity = 0 THEN 1 ELSE 0 END)               empty_cnt,
               SUM(CASE WHEN i.quantity > 0 AND i.quantity <= i.min_threshold
                        THEN 1 ELSE 0 END)                                    low_cnt,
               SUM(i.quantity * f.unit_price)                                 total_value
        FROM inventory i
        JOIN form_types f ON i.form_type_id = f.id
        JOIN branches b ON i.branch_id = b.id
        WHERE {where_clause}
        GROUP BY f.id, f.name, f.unit, f.unit_detail, f.unit_price
        ORDER BY f.name
    ''', params).fetchall()

    grand_total_qty   = sum(r['total_qty']   or 0 for r in summary_rows)
    grand_total_value = sum(r['total_value'] or 0 for r in summary_rows)

    from datetime import date
    from collections import defaultdict
    today = date.today()
    month_labels = []
    y, m = today.year, today.month
    for _ in range(6):
        month_labels.insert(0, f'{y}-{m:02d}')
        m -= 1
        if m == 0: m, y = 12, y - 1

    if USE_SQLITE:
        _ph = ','.join(['?' for _ in month_labels])
        mo_conditions = [
            "t.type = 'OUT'",
            f"COALESCE(t.period_month, strftime('%Y-%m', t.created_at)) IN ({_ph})"
        ]
        mo_params = list(month_labels)
    else:
        mo_conditions = [
            "t.type = 'OUT'",
            f"COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM')) = ANY(%s)"
        ]
        mo_params = [month_labels]
    if session.get('role') != 'admin' and session.get('branch_id'):
        mo_conditions.append('t.from_branch_id = %s')
        mo_params.append(session['branch_id'])
    elif bf:
        mo_conditions.append('t.from_branch_id = %s')
        mo_params.append(bf)
    if ff:
        mo_conditions.append('t.form_type_id = %s')
        mo_params.append(ff)

    monthly_raw = conn.execute(f'''
        SELECT f.id form_type_id, f.name form_name, f.unit,
               COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM')) mo,
               SUM(t.quantity) qty
        FROM transactions t
        JOIN form_types f ON t.form_type_id = f.id
        WHERE {" AND ".join(mo_conditions)}
        GROUP BY f.id, COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM'))
        ORDER BY f.name, mo
    ''', mo_params).fetchall()

    monthly_pivot = defaultdict(lambda: defaultdict(int))
    monthly_meta = {}
    for r in monthly_raw:
        monthly_pivot[r['form_type_id']][r['mo']] += r['qty']
        monthly_meta[r['form_type_id']] = (r['form_name'], r['unit'])

    monthly_rows = []
    for fid_key in sorted(monthly_pivot, key=lambda x: monthly_meta[x][0]):
        fname, unit = monthly_meta[fid_key]
        vals = [monthly_pivot[fid_key].get(mo, 0) for mo in month_labels]
        monthly_rows.append({'form_name': fname, 'unit': unit,
                             'vals': vals, 'total': sum(vals)})
    monthly_totals = [sum(r['vals'][i] for r in monthly_rows) for i in range(6)]

    # 관리자 지점별 섹션 뷰용 그룹 데이터
    branches_rows = []
    if session.get('role') == 'admin':
        from collections import OrderedDict
        _grp = OrderedDict()
        for r in rows:
            key = (r['branch_type'], r['branch_code'], r['branch_name'])
            if key not in _grp:
                _grp[key] = {'type': r['branch_type'], 'code': r['branch_code'],
                             'name': r['branch_name'], 'forms': [],
                             'total_qty': 0, 'low_cnt': 0, 'empty_cnt': 0}
            g = _grp[key]
            g['forms'].append(r)
            g['total_qty'] += r['quantity']
            if r['quantity'] == 0:
                g['empty_cnt'] += 1
            elif r['quantity'] <= r['min_threshold']:
                g['low_cnt'] += 1
        branches_rows = list(_grp.values())

    conn.close()
    return render_template('inventory.html',
                           rows=rows, summary_rows=summary_rows,
                           grand_total_qty=grand_total_qty,
                           grand_total_value=grand_total_value,
                           monthly_rows=monthly_rows,
                           monthly_totals=monthly_totals,
                           month_labels=month_labels,
                           branches=branches, form_types=form_types,
                           branches_rows=branches_rows,
                           bf=bf, ff=ff)


@app.route('/inbound', methods=['GET', 'POST'])
@login_required
def inbound():
    T = _get_T()
    conn = get_db()
    if request.method == 'POST':
        if session.get('role') != 'admin':
            if not session.get('branch_id'):
                flash(T('flash.no_branch'), 'danger')
                conn.close()
                return redirect(url_for('dashboard'))
            bid = str(session['branch_id'])
        else:
            bid = request.form['branch_id']
        fid = request.form['form_type_id']
        qty = int(request.form['quantity'])
        notes = request.form.get('notes', '')
        from datetime import date as _date
        tx_date = request.form.get('transaction_date') or _date.today().isoformat()

        conn.execute('''
            INSERT INTO inventory (branch_id, form_type_id, quantity, last_updated)
            VALUES (%s,%s,%s,NOW())
            ON CONFLICT(branch_id, form_type_id) DO UPDATE SET
              quantity = inventory.quantity + EXCLUDED.quantity,
              last_updated = NOW()
        ''', (bid, fid, qty))
        conn.execute(
            "INSERT INTO transactions "
            "(type, form_type_id, to_branch_id, quantity, notes, created_by, transaction_date) "
            "VALUES ('IN',%s,%s,%s,%s,%s,%s)",
            (fid, bid, qty, notes, session['username'], tx_date)
        )
        conn.commit()

        b = conn.execute('SELECT name FROM branches WHERE id=%s', (bid,)).fetchone()
        f = conn.execute('SELECT name FROM form_types WHERE id=%s', (fid,)).fetchone()
        # 입고 후에도 여전히 부족한 경우 알림 (기존 미읽음 없을 때만)
        inv_after = conn.execute(
            'SELECT quantity, min_threshold FROM inventory WHERE branch_id=%s AND form_type_id=%s', (bid, fid)
        ).fetchone()
        if inv_after and f and inv_after['quantity'] <= inv_after['min_threshold']:
            dup_notif = conn.execute(
                "SELECT id FROM notifications WHERE branch_id=%s AND is_read=0 "
                "AND message LIKE %s LIMIT 1",
                (bid, f'%{f["name"]}%')
            ).fetchone()
            if not dup_notif:
                status_label = '소진' if inv_after['quantity'] == 0 else '부족'
                conn.execute(
                    "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
                    (bid, f'[재고{status_label}] {b["name"]} — {f["name"]} 잔여 {inv_after["quantity"]}개')
                )
                conn.commit()
        flash(T('flash.inbound_done').format(branch=b['name'], form=f['name'], qty=qty, date=tx_date), 'success')
        conn.close()
        return redirect(url_for('inbound'))

    role = session.get('role')
    bid  = session.get('branch_id')
    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    form_types = conn.execute('SELECT * FROM form_types WHERE is_active ORDER BY sort_order').fetchall()

    bulk_branch_filter = request.args.get('branch_id', '')
    inventory_rows = _bulk_inventory_rows(conn, role, bid, bulk_branch_filter)
    conn.close()
    from datetime import date
    return render_template('inbound.html', branches=branches, form_types=form_types,
                           selected_branch=session.get('branch_id'),
                           today=date.today().isoformat(),
                           inventory_rows=inventory_rows,
                           selected_branch_id=bulk_branch_filter,
                           active_tab=request.args.get('tab', 'individual'))


def _bulk_inventory_rows(conn, role, my_bid, branch_filter):
    """개별/일괄 입출고 탭의 재고 목록 조회 (관리자는 지점 필터, 직원은 본인 지점 고정)"""
    if role == 'admin':
        if branch_filter:
            return conn.execute('''
                SELECT i.branch_id, i.form_type_id, i.quantity,
                       f.name form_name, f.unit, i.min_threshold,
                       b.name branch_name, b.code branch_code
                FROM inventory i
                JOIN form_types f ON i.form_type_id=f.id
                JOIN branches  b ON i.branch_id=b.id
                WHERE i.branch_id=%s
                ORDER BY f.name
            ''', (branch_filter,)).fetchall()
        return conn.execute('''
            SELECT i.branch_id, i.form_type_id, i.quantity,
                   f.name form_name, f.unit, i.min_threshold,
                   b.name branch_name, b.code branch_code
            FROM inventory i
            JOIN form_types f ON i.form_type_id=f.id
            JOIN branches  b ON i.branch_id=b.id
            ORDER BY b.code, f.name
        ''').fetchall()
    return conn.execute('''
        SELECT i.branch_id, i.form_type_id, i.quantity,
               f.name form_name, f.unit, i.min_threshold,
               b.name branch_name, b.code branch_code
        FROM inventory i
        JOIN form_types f ON i.form_type_id=f.id
        JOIN branches  b ON i.branch_id=b.id
        WHERE i.branch_id=%s
        ORDER BY f.name
    ''', (my_bid,)).fetchall()


@app.route('/outbound', methods=['GET', 'POST'])
@login_required
def outbound():
    T = _get_T()
    conn = get_db()
    if request.method == 'POST':
        if session.get('role') != 'admin':
            if not session.get('branch_id'):
                flash(T('flash.no_branch'), 'danger')
                conn.close()
                return redirect(url_for('dashboard'))
            bid = str(session['branch_id'])
        else:
            bid = request.form['branch_id']
        fid = request.form['form_type_id']
        qty = int(request.form['quantity'])
        notes = request.form.get('notes', '')
        from datetime import date as _date
        tx_date = request.form.get('transaction_date') or _date.today().isoformat()
        period_month = tx_date[:7]  # YYYY-MM

        cur = conn.execute(
            'SELECT quantity FROM inventory WHERE branch_id=%s AND form_type_id=%s',
            (bid, fid)
        ).fetchone()
        if not cur or cur['quantity'] < qty:
            flash(T('flash.stock_insufficient'), 'danger')
            conn.close()
            return redirect(url_for('outbound'))

        conn.execute(
            'UPDATE inventory SET quantity=quantity-%s, last_updated=NOW() WHERE branch_id=%s AND form_type_id=%s',
            (qty, bid, fid)
        )
        conn.execute(
            "INSERT INTO transactions "
            "(type, form_type_id, from_branch_id, quantity, notes, created_by, period_month, transaction_date) "
            "VALUES ('OUT',%s,%s,%s,%s,%s,%s,%s)",
            (fid, bid, qty, notes, session['username'], period_month, tx_date)
        )
        conn.commit()
        # 출고 후 재고 부족/소진 즉시 알림
        inv_after = conn.execute(
            'SELECT quantity, min_threshold FROM inventory '
            'WHERE branch_id=%s AND form_type_id=%s', (bid, fid)
        ).fetchone()
        if inv_after and inv_after['quantity'] <= inv_after['min_threshold']:
            b_name = conn.execute('SELECT name FROM branches WHERE id=%s', (bid,)).fetchone()
            f_name = conn.execute('SELECT name FROM form_types WHERE id=%s', (fid,)).fetchone()
            if b_name and f_name:
                dup_notif = conn.execute(
                    "SELECT id FROM notifications WHERE branch_id=%s AND is_read=0 "
                    "AND message LIKE %s LIMIT 1",
                    (bid, f'%{f_name["name"]}%')
                ).fetchone()
                if not dup_notif:
                    status_label = '소진' if inv_after['quantity'] == 0 else '부족'
                    conn.execute(
                        "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
                        (bid, f'[재고{status_label}] {b_name["name"]} — {f_name["name"]} 잔여 {inv_after["quantity"]}개')
                    )
                    conn.commit()
        flash(T('flash.outbound_done').format(date=tx_date), 'success')
        conn.close()
        return redirect(url_for('outbound'))

    role = session.get('role')
    bid  = session.get('branch_id')
    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    form_types = conn.execute('SELECT * FROM form_types WHERE is_active ORDER BY sort_order').fetchall()

    bulk_branch_filter = request.args.get('branch_id', '')
    inventory_rows = _bulk_inventory_rows(conn, role, bid, bulk_branch_filter)
    conn.close()
    from datetime import date
    return render_template('outbound.html', branches=branches, form_types=form_types,
                           selected_branch=session.get('branch_id'),
                           today=date.today().isoformat(),
                           inventory_rows=inventory_rows,
                           selected_branch_id=bulk_branch_filter,
                           active_tab=request.args.get('tab', 'individual'))


_TR_SELECT = '''
    SELECT tr.id, tr.from_branch_id, tr.to_branch_id, tr.form_type_id,
           tr.quantity, tr.notes, tr.status, tr.reject_reason,
           tr.requested_by, tr.approved_by, tr.created_at, tr.updated_at,
           fb.name from_branch_name, fb.code from_branch_code,
           tb.name to_branch_name,  tb.code to_branch_code,
           f.name form_name, f.unit,
           COALESCE(inv.quantity, 0) stock_qty
    FROM transfer_requests tr
    JOIN branches  fb  ON tr.from_branch_id = fb.id
    JOIN branches  tb  ON tr.to_branch_id   = tb.id
    JOIN form_types f  ON tr.form_type_id   = f.id
    LEFT JOIN inventory inv ON inv.branch_id = tr.from_branch_id
                            AND inv.form_type_id = tr.form_type_id
'''


@app.route('/transfer', methods=['GET', 'POST'])
@login_required
def transfer():
    T = _get_T()
    conn = get_db()
    role = session.get('role')
    bid  = session.get('branch_id')

    if request.method == 'POST':
        if role != 'admin':
            if not bid:
                flash(T('flash.no_branch'), 'danger')
                conn.close()
                return redirect(url_for('dashboard'))
            to_bid = str(bid)
        else:
            to_bid = request.form.get('to_branch_id', '')

        from_bid = request.form.get('from_branch_id', '')
        fid      = request.form.get('form_type_id', '')
        notes    = request.form.get('notes', '')
        notify_email = request.form.get('notify_email', '').strip()
        try:
            qty = int(request.form['quantity'])
        except (ValueError, KeyError):
            flash(T('flash.invalid_qty'), 'danger')
            conn.close()
            return redirect(url_for('transfer'))

        if not from_bid or not fid or not to_bid:
            flash(T('flash.required_fields'), 'danger')
            conn.close()
            return redirect(url_for('transfer'))
        if from_bid == to_bid:
            flash(T('flash.same_branch'), 'danger')
            conn.close()
            return redirect(url_for('transfer'))
        if qty <= 0:
            flash(T('flash.qty_min_1'), 'danger')
            conn.close()
            return redirect(url_for('transfer'))

        from_b = conn.execute('SELECT name, email FROM branches WHERE id=%s', (from_bid,)).fetchone()
        to_b   = conn.execute('SELECT name, email FROM branches WHERE id=%s', (to_bid,)).fetchone()
        ft     = conn.execute('SELECT name, unit FROM form_types WHERE id=%s', (fid,)).fetchone()
        if not from_b or not to_b or not ft:
            flash(T('flash.invalid_request'), 'danger')
            conn.close()
            return redirect(url_for('transfer'))

        # 동일 조합 PENDING 중복 신청 방지
        dup = conn.execute(
            "SELECT id FROM transfer_requests "
            "WHERE from_branch_id=%s AND to_branch_id=%s AND form_type_id=%s AND status='PENDING'",
            (from_bid, to_bid, fid)
        ).fetchone()
        if dup:
            flash(T('flash.duplicate_transfer').format(id=dup['id']), 'warning')
            conn.close()
            return redirect(url_for('transfer'))

        conn.execute(
            "INSERT INTO transfer_requests "
            "(from_branch_id, to_branch_id, form_type_id, quantity, notes, requested_by, notify_email) "
            "VALUES (%s,%s,%s,%s,%s,%s,%s)",
            (from_bid, to_bid, fid, qty, notes, session['username'], notify_email)
        )
        msg_from = (f"[이전 신청] {to_b['name']}에서 "
                    f"{ft['name']} {qty}{ft['unit']} 이전을 요청했습니다.")
        conn.execute(
            "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
            (from_bid, msg_from)
        )
        msg_to = (f"[이전 신청] {from_b['name']}에 "
                  f"{ft['name']} {qty}{ft['unit']} 이전 신청이 완료되었습니다.")
        conn.execute(
            "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
            (to_bid, msg_to)
        )
        conn.commit()
        # 이메일 발송 — 요청 받은 지점(from_bid)에만 발송
        send_mail(
            [from_b['email']],
            f"[ZEGO 이전 신청] {to_b['name']} → {from_b['name']} {ft['name']} {qty}{ft['unit']}",
            f"{to_b['name']} 지점에서 {ft['name']} {qty}{ft['unit']} 이전을 요청했습니다.\n\n"
            f"ZEGO에 로그인하여 받은 신청 탭에서 승인 또는 반려해 주세요."
        )
        flash(T('flash.transfer_request_done').format(branch=from_b['name']), 'success')
        conn.close()
        return redirect(url_for('transfer') + '?tab=outbox')

    # GET — mark notifications read for this branch
    if bid:
        try:
            conn.execute(
                'UPDATE notifications SET is_read=1 WHERE branch_id=%s AND is_read=0', (bid,)
            )
            conn.commit()
        except Exception:
            pass

    branches   = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    form_types = conn.execute('SELECT * FROM form_types WHERE is_active ORDER BY sort_order').fetchall()

    if role == 'admin':
        inbox = []   # 관리자는 받은신청(inbox) 미사용
    elif bid:
        inbox = conn.execute(
            _TR_SELECT + ' WHERE tr.from_branch_id=%s AND tr.status=%s ORDER BY tr.created_at DESC',
            (bid, 'PENDING')
        ).fetchall()
    else:
        inbox = []

    if role == 'admin':
        outbox = conn.execute(
            _TR_SELECT + ' ORDER BY tr.created_at DESC LIMIT 200'
        ).fetchall()
    elif bid:
        outbox = conn.execute(
            _TR_SELECT + ' WHERE tr.to_branch_id=%s ORDER BY tr.created_at DESC LIMIT 100',
            (bid,)
        ).fetchall()
    else:
        outbox = []

    conn.close()
    default_tab = 'history' if role == 'admin' else 'request'
    active_tab  = request.args.get('tab', default_tab)
    return render_template('transfer.html',
                           branches=branches, form_types=form_types,
                           inbox=inbox, outbox=outbox,
                           selected_branch=bid,
                           active_tab=active_tab,
                           inbox_count=len(inbox))


@app.route('/transfer/requests/<int:req_id>/approve', methods=['POST'])
@login_required
def approve_transfer(req_id):
    T = _get_T()
    conn = get_db()
    req = conn.execute(
        _TR_SELECT + ' WHERE tr.id=%s', (req_id,)
    ).fetchone()
    if not req:
        flash(T('flash.request_not_found'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')

    role = session.get('role')
    bid  = session.get('branch_id')
    if role != 'admin' and bid != req['from_branch_id']:
        flash(T('flash.no_approve_perm'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')
    if req['status'] != 'PENDING':
        flash(T('flash.already_processed'), 'warning')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')

    stock = conn.execute(
        'SELECT quantity FROM inventory WHERE branch_id=%s AND form_type_id=%s',
        (req['from_branch_id'], req['form_type_id'])
    ).fetchone()
    avail = stock['quantity'] if stock else 0
    if avail < req['quantity']:
        flash(T('flash.stock_low_approve').format(avail=avail), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')

    notify_email = request.form.get('notify_email', '').strip()

    conn.execute(
        "UPDATE transfer_requests SET status='APPROVED', approved_by=%s, updated_at=NOW() WHERE id=%s",
        (session['username'], req_id)
    )
    msg = (f"[이전 승인] {req['from_branch_name']}에서 "
           f"{req['form_name']} {req['quantity']}{req['unit']} 이전이 승인되었습니다. "
           f"실물 수령 후 확인을 눌러주세요.")
    conn.execute(
        "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
        (req['to_branch_id'], msg)
    )
    to_email = conn.execute('SELECT email FROM branches WHERE id=%s', (req['to_branch_id'],)).fetchone()
    conn.commit()

    # 이메일 통보 (옵션)
    if notify_email:
        email_subject = f"[ZEGO] 이전 요청 승인 — {req['form_name']}"
        email_body = f"""
        <div style="font-family:sans-serif;max-width:500px">
          <h3 style="color:#16A34A">이전 요청이 승인되었습니다</h3>
          <table style="border-collapse:collapse;width:100%">
            <tr><td style="padding:6px;font-weight:bold">양식명</td><td style="padding:6px">{req['form_name']}</td></tr>
            <tr style="background:#f9f9f9"><td style="padding:6px;font-weight:bold">수량</td><td style="padding:6px">{req['quantity']} {req['unit']}</td></tr>
            <tr><td style="padding:6px;font-weight:bold">발신 지점</td><td style="padding:6px">{req['from_branch_name']}</td></tr>
            <tr style="background:#f9f9f9"><td style="padding:6px;font-weight:bold">승인자</td><td style="padding:6px">{session['username']}</td></tr>
          </table>
          <p style="color:#666;margin-top:12px">실물 수령 후 ZEGO에서 수령 확인을 눌러주세요.</p>
          <p style="color:#666;font-size:0.85em">ZEGO 재고관리 시스템 자동 발송</p>
        </div>
        """
        send_email(notify_email, email_subject, email_body)

    flash(T('flash.approved_notified'), 'success')
    conn.close()
    send_mail(
        [to_email['email'] if to_email else None],
        f"[ZEGO 이전 승인] {req['from_branch_name']} → {req['form_name']} {req['quantity']}{req['unit']}",
        f"{req['from_branch_name']} 지점에서 {req['form_name']} {req['quantity']}{req['unit']} 이전이 승인되었습니다.\n\n"
        f"실물 수령 후 ZEGO에 로그인하여 수령 확인을 눌러주세요."
    )
    return redirect(url_for('transfer') + '?tab=inbox')


@app.route('/transfer/requests/<int:req_id>/reject', methods=['POST'])
@login_required
def reject_transfer(req_id):
    T = _get_T()
    conn = get_db()
    req = conn.execute(
        _TR_SELECT + ' WHERE tr.id=%s', (req_id,)
    ).fetchone()
    if not req:
        flash(T('flash.request_not_found'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')

    role = session.get('role')
    bid  = session.get('branch_id')
    if role != 'admin' and bid != req['from_branch_id']:
        flash(T('flash.no_reject_perm'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')
    if req['status'] != 'PENDING':
        flash(T('flash.already_processed'), 'warning')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')

    reason = request.form.get('reject_reason', '').strip()
    if not reason:
        flash(T('flash.reject_reason_required'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=inbox')

    notify_email = request.form.get('notify_email', '').strip()

    conn.execute(
        "UPDATE transfer_requests SET status='REJECTED', reject_reason=%s, "
        "approved_by=%s, updated_at=NOW() WHERE id=%s",
        (reason, session['username'], req_id)
    )
    msg = (f"[이전 반려] {req['from_branch_name']}에서 "
           f"{req['form_name']} {req['quantity']}{req['unit']} 이전이 반려되었습니다. "
           f"사유: {reason}")
    conn.execute(
        "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
        (req['to_branch_id'], msg)
    )
    to_email = conn.execute('SELECT email FROM branches WHERE id=%s', (req['to_branch_id'],)).fetchone()
    conn.commit()

    # 이메일 통보 (옵션)
    if notify_email:
        email_subject = f"[ZEGO] 이전 요청 반려 — {req['form_name']}"
        email_body = f"""
        <div style="font-family:sans-serif;max-width:500px">
          <h3 style="color:#DC2626">이전 요청이 반려되었습니다</h3>
          <table style="border-collapse:collapse;width:100%">
            <tr><td style="padding:6px;font-weight:bold">양식명</td><td style="padding:6px">{req['form_name']}</td></tr>
            <tr style="background:#f9f9f9"><td style="padding:6px;font-weight:bold">수량</td><td style="padding:6px">{req['quantity']} {req['unit']}</td></tr>
            <tr><td style="padding:6px;font-weight:bold">발신 지점</td><td style="padding:6px">{req['from_branch_name']}</td></tr>
            <tr style="background:#f9f9f9"><td style="padding:6px;font-weight:bold">반려 사유</td><td style="padding:6px">{reason}</td></tr>
          </table>
          <p style="color:#666;font-size:0.85em;margin-top:16px">ZEGO 재고관리 시스템 자동 발송</p>
        </div>
        """
        send_email(notify_email, email_subject, email_body)

    flash(T('flash.rejected_notified'), 'success')
    conn.close()
    send_mail(
        [to_email['email'] if to_email else None],
        f"[ZEGO 이전 반려] {req['from_branch_name']} → {req['form_name']} {req['quantity']}{req['unit']}",
        f"{req['from_branch_name']} 지점에서 {req['form_name']} {req['quantity']}{req['unit']} 이전이 반려되었습니다.\n\n"
        f"반려 사유: {reason}"
    )
    return redirect(url_for('transfer') + '?tab=inbox')


@app.route('/transfer/requests/<int:req_id>/confirm', methods=['POST'])
@login_required
def confirm_transfer(req_id):
    T = _get_T()
    conn = get_db()
    req = conn.execute(
        _TR_SELECT + ' WHERE tr.id=%s', (req_id,)
    ).fetchone()
    if not req:
        flash(T('flash.request_not_found'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=outbox')

    role = session.get('role')
    bid  = session.get('branch_id')
    if role != 'admin' and bid != req['to_branch_id']:
        flash(T('flash.no_confirm_perm'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=outbox')
    if req['status'] != 'APPROVED':
        flash(T('flash.confirm_approved_only'), 'warning')
        conn.close()
        return redirect(url_for('transfer') + '?tab=outbox')

    qty      = req['quantity']
    from_bid = req['from_branch_id']
    to_bid   = req['to_branch_id']
    fid      = req['form_type_id']

    stock = conn.execute(
        'SELECT quantity FROM inventory WHERE branch_id=%s AND form_type_id=%s',
        (from_bid, fid)
    ).fetchone()
    if not stock or stock['quantity'] < qty:
        flash(T('flash.source_stock_low'), 'danger')
        conn.close()
        return redirect(url_for('transfer') + '?tab=outbox')

    conn.execute(
        'UPDATE inventory SET quantity=quantity-%s, last_updated=NOW() '
        'WHERE branch_id=%s AND form_type_id=%s',
        (qty, from_bid, fid)
    )
    conn.execute('''
        INSERT INTO inventory (branch_id, form_type_id, quantity, last_updated)
        VALUES (%s,%s,%s,NOW())
        ON CONFLICT(branch_id, form_type_id) DO UPDATE SET
          quantity     = inventory.quantity + EXCLUDED.quantity,
          last_updated = NOW()
    ''', (to_bid, fid, qty))
    conn.execute(
        "INSERT INTO transactions "
        "(type, form_type_id, from_branch_id, to_branch_id, quantity, notes, created_by) "
        "VALUES ('TRANSFER',%s,%s,%s,%s,%s,%s)",
        (fid, from_bid, to_bid, qty, req['notes'] or '', session['username'])
    )
    conn.execute(
        "UPDATE transfer_requests SET status='CONFIRMED', updated_at=NOW() WHERE id=%s",
        (req_id,)
    )
    conn.commit()
    flash(T('flash.confirm_done').format(name=req['form_name'], qty=qty, unit=req['unit']), 'success')
    conn.close()
    return redirect(url_for('transfer') + '?tab=outbox')


@app.route('/transactions')
@login_required
def transactions():
    conn = get_db()
    branches   = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    form_types = conn.execute('SELECT * FROM form_types WHERE is_active ORDER BY sort_order').fetchall()

    bf        = request.args.get('branch_id', '')
    ff        = request.args.get('form_type_id', '')
    tf        = request.args.get('type', '')
    month_f   = request.args.get('month_f', '')
    date_from = request.args.get('date_from', '')
    date_to   = request.args.get('date_to', '')

    conditions, params = ['1=1'], []
    role = session.get('role')
    bid  = session.get('branch_id')
    if role != 'admin' and bid:
        conditions.append('(t.from_branch_id=%s OR t.to_branch_id=%s)')
        params.extend([bid, bid])
    elif bf:
        conditions.append('(t.from_branch_id=%s OR t.to_branch_id=%s)')
        params.extend([bf, bf])
    if ff:
        conditions.append('t.form_type_id=%s'); params.append(ff)
    if tf:
        conditions.append('t.type=%s'); params.append(tf)
    if month_f:
        conditions.append("TO_CHAR(t.transaction_date, 'YYYY-MM') = %s"); params.append(month_f)
    if date_from:
        conditions.append('t.transaction_date >= %s'); params.append(date_from)
    if date_to:
        conditions.append('t.transaction_date <= %s'); params.append(date_to)

    rows = conn.execute(f'''
        SELECT t.*, f.name form_name, f.unit,
               fb.name from_branch_name, fb.code from_branch_code,
               tb.name to_branch_name,   tb.code to_branch_code
        FROM transactions t
        JOIN form_types f ON t.form_type_id = f.id
        LEFT JOIN branches fb ON t.from_branch_id = fb.id
        LEFT JOIN branches tb ON t.to_branch_id   = tb.id
        WHERE {" AND ".join(conditions)}
        ORDER BY t.transaction_date DESC, t.created_at DESC LIMIT 300
    ''', params).fetchall()
    conn.close()
    return render_template('transactions.html', rows=rows, branches=branches, form_types=form_types,
                           bf=bf, ff=ff, tf=tf, month_f=month_f,
                           date_from=date_from, date_to=date_to)


@app.route('/transactions/<int:tx_id>/edit', methods=['POST'])
@login_required
def transaction_edit(tx_id):
    T = _get_T()
    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    role = session.get('role')
    bid  = session.get('branch_id')
    data = request.get_json(silent=True) or {}

    tx = conn.execute(
        f'SELECT * FROM transactions WHERE id={ph}', (tx_id,)
    ).fetchone()
    if not tx:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.record_not_found')}), 404
    if tx['type'] != 'OUT':
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.outbound_only_editable')}), 400
    if tx.get('is_cancelled'):
        conn.close()
        return jsonify({'ok': False, 'msg': _get_T()('srv.tx_cancelled_no_edit')}), 400
    if role != 'admin' and tx['from_branch_id'] != bid:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.no_permission')}), 403

    try:
        new_qty = int(data.get('quantity', tx['quantity']))
    except (TypeError, ValueError):
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.qty_invalid')}), 400
    if new_qty <= 0:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.qty_min_1')}), 400

    from datetime import date as _date
    new_date  = (data.get('transaction_date') or str(tx['transaction_date'] or _date.today().isoformat()))[:10]
    new_notes = (data.get('notes') or '').strip()

    old_qty  = tx['quantity']
    qty_diff = new_qty - old_qty   # 양수: 더 차감, 음수: 재고 복원

    if qty_diff != 0:
        inv = conn.execute(
            f'SELECT quantity FROM inventory WHERE branch_id={ph} AND form_type_id={ph}',
            (tx['from_branch_id'], tx['form_type_id'])
        ).fetchone()
        cur_inv = inv['quantity'] if inv else 0
        new_inv = cur_inv - qty_diff
        if new_inv < 0:
            conn.close()
            return jsonify({'ok': False, 'msg': T('flash.stock_low_edit').format(cur=cur_inv, diff=qty_diff)}), 400
        conn.execute(
            f'UPDATE inventory SET quantity={ph}, last_updated=NOW() '
            f'WHERE branch_id={ph} AND form_type_id={ph}',
            (new_inv, tx['from_branch_id'], tx['form_type_id'])
        )

    conn.execute(
        f'UPDATE transactions SET quantity={ph}, transaction_date={ph}, period_month={ph}, notes={ph} '
        f'WHERE id={ph}',
        (new_qty, new_date, new_date[:7], new_notes, tx_id)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'new_qty': new_qty, 'new_date': new_date, 'new_notes': new_notes})


@app.route('/transactions/<int:tx_id>/cancel', methods=['POST'])
@login_required
def transaction_cancel(tx_id):
    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    role = session.get('role')
    bid  = session.get('branch_id')

    tx = conn.execute(f'SELECT * FROM transactions WHERE id={ph}', (tx_id,)).fetchone()
    if not tx:
        conn.close()
        return jsonify({'ok': False, 'msg': _get_T()('srv.tx_not_found')}), 404
    if tx['type'] != 'OUT':
        conn.close()
        return jsonify({'ok': False, 'msg': _get_T()('srv.tx_only_out')}), 400
    if tx.get('is_cancelled'):
        conn.close()
        return jsonify({'ok': False, 'msg': _get_T()('srv.tx_already')}), 400
    if role != 'admin' and tx['from_branch_id'] != bid:
        conn.close()
        return jsonify({'ok': False, 'msg': _get_T()('flash.no_permission')}), 403

    conn.execute(
        f'UPDATE inventory SET quantity=quantity+{ph}, last_updated=NOW() '
        f'WHERE branch_id={ph} AND form_type_id={ph}',
        (tx['quantity'], tx['from_branch_id'], tx['form_type_id'])
    )
    conn.execute(
        f'UPDATE transactions SET is_cancelled=TRUE, cancelled_by={ph}, cancelled_at=NOW() '
        f'WHERE id={ph}',
        (session['username'], tx_id)
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True, 'cancelled_by': session['username']})


@app.route('/report')
@login_required
def report():
    conn = get_db()
    bid  = session.get('branch_id')
    role = session.get('role')

    b_cond = f'AND b.id={bid}'          if role != 'admin' and bid else ''
    i_cond = f'AND i.branch_id={bid}'   if role != 'admin' and bid else ''
    t_cond = f'AND (t.from_branch_id={bid} OR t.to_branch_id={bid})' if role != 'admin' and bid else ''

    summary = conn.execute(f'''
        SELECT b.code, b.name, b.type,
               COUNT(CASE WHEN i.quantity=0 THEN 1 END) empty_cnt,
               COUNT(CASE WHEN i.quantity>0 AND i.quantity<=i.min_threshold THEN 1 END) low_cnt,
               COUNT(CASE WHEN i.quantity>i.min_threshold THEN 1 END) ok_cnt,
               COALESCE(SUM(i.quantity*f.unit_price),0) total_value
        FROM branches b
        LEFT JOIN inventory i  ON b.id=i.branch_id
        LEFT JOIN form_types f ON i.form_type_id=f.id
        WHERE 1=1 {b_cond}
        GROUP BY b.id, b.code, b.name, b.type ORDER BY b.type, b.code
    ''').fetchall()

    monthly_raw = conn.execute(f'''
        SELECT TO_CHAR(t.created_at, 'YYYY-MM') mo, t.type,
               COUNT(*) tx_count, COALESCE(SUM(t.quantity),0) total_qty
        FROM transactions t
        WHERE t.created_at >= CURRENT_DATE - INTERVAL '6 months'
          AND COALESCE(t.is_cancelled, FALSE) = FALSE {t_cond}
        GROUP BY TO_CHAR(t.created_at, 'YYYY-MM'), t.type ORDER BY TO_CHAR(t.created_at, 'YYYY-MM') ASC
    ''').fetchall()

    months_set = sorted({r['mo'] for r in monthly_raw})
    def _monthly_vals(tx_type):
        m = {r['mo']: r['total_qty'] for r in monthly_raw if r['type'] == tx_type}
        return [m.get(mo, 0) for mo in months_set]
    chart_monthly = {
        'labels':   months_set,
        'in':       _monthly_vals('IN'),
        'out':      _monthly_vals('OUT'),
        'transfer': _monthly_vals('TRANSFER'),
    }

    status_row = conn.execute(f'''
        SELECT COUNT(CASE WHEN i.quantity=0 THEN 1 END) empty_cnt,
               COUNT(CASE WHEN i.quantity>0 AND i.quantity<=i.min_threshold THEN 1 END) low_cnt,
               COUNT(CASE WHEN i.quantity>i.min_threshold THEN 1 END) ok_cnt
        FROM inventory i
        JOIN form_types f ON i.form_type_id=f.id
        WHERE 1=1 {i_cond}
    ''').fetchone()
    chart_status = {
        'ok':    status_row['ok_cnt']    or 0,
        'low':   status_row['low_cnt']   or 0,
        'empty': status_row['empty_cnt'] or 0,
    }

    chart_branch_qty = conn.execute(f'''
        SELECT b.code label, b.type btype, COALESCE(SUM(i.quantity),0) qty
        FROM branches b
        LEFT JOIN inventory i ON b.id=i.branch_id
        WHERE 1=1 {b_cond}
        GROUP BY b.id, b.code, b.type HAVING COALESCE(SUM(i.quantity),0)>0 ORDER BY qty DESC LIMIT 20
    ''').fetchall()

    chart_branch_status = conn.execute(f'''
        SELECT b.code label,
               COALESCE(SUM(CASE WHEN i.quantity=0 THEN 1 ELSE 0 END),0) empty_cnt,
               COALESCE(SUM(CASE WHEN i.quantity>0 AND i.quantity<=i.min_threshold THEN 1 ELSE 0 END),0) low_cnt,
               COALESCE(SUM(CASE WHEN i.quantity>i.min_threshold THEN 1 ELSE 0 END),0) ok_cnt
        FROM branches b
        LEFT JOIN inventory i  ON b.id=i.branch_id
        LEFT JOIN form_types f ON i.form_type_id=f.id
        WHERE 1=1 {b_cond}
        GROUP BY b.id, b.code, b.type
        HAVING (COALESCE(SUM(CASE WHEN i.quantity=0 THEN 1 ELSE 0 END),0) +
                COALESCE(SUM(CASE WHEN i.quantity>0 AND i.quantity<=i.min_threshold THEN 1 ELSE 0 END),0) +
                COALESCE(SUM(CASE WHEN i.quantity>i.min_threshold THEN 1 ELSE 0 END),0)) > 0
        ORDER BY b.type, b.code
    ''').fetchall()

    chart_top_out = conn.execute(f'''
        SELECT f.name label, COALESCE(SUM(t.quantity),0) qty
        FROM transactions t
        JOIN form_types f ON t.form_type_id=f.id
        WHERE t.type='OUT' AND COALESCE(t.is_cancelled, FALSE) = FALSE
          AND t.created_at >= CURRENT_DATE - INTERVAL '30 days' {t_cond}
        GROUP BY f.id, f.name ORDER BY qty DESC LIMIT 10
    ''').fetchall()

    chart_form_qty = conn.execute(f'''
        SELECT f.name label, COALESCE(SUM(i.quantity),0) qty
        FROM form_types f
        LEFT JOIN inventory i ON f.id=i.form_type_id
        WHERE 1=1 {i_cond}
        GROUP BY f.id, f.name HAVING COALESCE(SUM(i.quantity),0)>0 ORDER BY qty DESC LIMIT 20
    ''').fetchall()

    flight_cond = f'AND fs.branch_id={bid}' if role != 'admin' and bid else ''
    flight_raw = conn.execute(f'''
        SELECT fs.year_month, SUM(fs.flight_count) total_flights
        FROM flight_schedule fs
        WHERE fs.year_month >= TO_CHAR(CURRENT_DATE - INTERVAL '6 months', 'YYYY-MM')
        {flight_cond}
        GROUP BY fs.year_month ORDER BY fs.year_month
    ''').fetchall()
    chart_flight = {
        'labels': [r['year_month'] for r in flight_raw],
        'data':   [r['total_flights'] for r in flight_raw],
    }

    conn.close()

    def _rows_to_chart(rows):
        return {'labels': [r['label'] for r in rows],
                'data':   [r['qty']   for r in rows]}

    return render_template('report.html',
        summary=summary, monthly=monthly_raw,
        chart_monthly      = chart_monthly,
        chart_status       = chart_status,
        chart_branch_qty   = _rows_to_chart(chart_branch_qty),
        chart_branch_status= {'labels': [r['label'] for r in chart_branch_status],
                               'ok':    [r['ok_cnt']    for r in chart_branch_status],
                               'low':   [r['low_cnt']   for r in chart_branch_status],
                               'empty': [r['empty_cnt'] for r in chart_branch_status]},
        chart_top_out      = _rows_to_chart(chart_top_out),
        chart_form_qty     = _rows_to_chart(chart_form_qty),
        chart_flight       = chart_flight,
    )


# ── 분기 신청 추정 ────────────────────────────────────────────────────────────

@app.route('/report/forecast')
@login_required
def forecast():
    import math
    from datetime import date
    from collections import defaultdict

    conn  = get_db()
    today = date.today()
    role  = session.get('role')
    bid   = session.get('branch_id')
    bf    = request.args.get('branch_id', '')

    cur_q        = (today.month - 1) // 3 + 1
    next_q       = cur_q % 4 + 1
    nq_y         = today.year + (1 if next_q == 1 else 0)
    nq_start_m   = (cur_q * 3) % 12 + 1
    nq_end_m     = nq_start_m + 2
    is_qend      = today.month in (3, 6, 9, 12)

    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()

    if role != 'admin':
        target_ids = [bid] if bid else []
    elif bf:
        target_ids = [int(bf)]
    else:
        target_ids = [b['id'] for b in branches]

    if not target_ids:
        conn.close()
        return render_template('forecast.html',
            forecast_sections=[], month_labels=[], branches=branches,
            today=today, cur_q=cur_q, next_q=next_q,
            nq_y=nq_y, nq_start_m=nq_start_m, nq_end_m=nq_end_m,
            is_qend=is_qend, bf=bf)

    id_str = ','.join(str(x) for x in target_ids)

    month_labels = []
    y, m = today.year, today.month - 1
    if m == 0: m, y = 12, y - 1
    for _ in range(6):
        month_labels.insert(0, f'{y}-{m:02d}')
        m -= 1
        if m == 0: m, y = 12, y - 1

    raw = conn.execute(f'''
        SELECT t.from_branch_id bid, f.id fid,
               f.name form_name, f.unit, f.unit_detail,
               COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM')) mo,
               SUM(t.quantity) qty
        FROM transactions t
        JOIN form_types f ON t.form_type_id = f.id
        WHERE t.type = 'OUT'
          AND COALESCE(t.is_cancelled, FALSE) = FALSE
          AND t.from_branch_id IN ({id_str})
          AND COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM'))
              BETWEEN TO_CHAR(CURRENT_DATE - INTERVAL '6 months', 'YYYY-MM')
                  AND TO_CHAR(CURRENT_DATE, 'YYYY-MM')
        GROUP BY t.from_branch_id, f.id, f.name, f.unit, f.unit_detail, COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM'))
    ''').fetchall()

    inv_map = {(r['branch_id'], r['form_type_id']): r['quantity']
               for r in conn.execute(
                   f'SELECT branch_id, form_type_id, quantity FROM inventory WHERE branch_id IN ({id_str})'
               ).fetchall()}

    # ── 운항편수 보정 인자 ────────────────────────────────────────────
    nq_months = []
    for i in range(3):
        m_i, y_i = nq_start_m + i, nq_y
        if m_i > 12: m_i -= 12; y_i += 1
        nq_months.append(f'{y_i}-{m_i:02d}')

    hist_ms = "'" + "','".join(month_labels) + "'"
    next_ms  = "'" + "','".join(nq_months) + "'"
    fh_rows = conn.execute(f'''
        SELECT branch_id, flight_count FROM flight_schedule
        WHERE branch_id IN ({id_str}) AND year_month IN ({hist_ms})
    ''').fetchall()
    fn_rows = conn.execute(f'''
        SELECT branch_id, flight_count FROM flight_schedule
        WHERE branch_id IN ({id_str}) AND year_month IN ({next_ms})
    ''').fetchall()

    flight_factor_map = {}
    flight_info_map   = {}
    for b_id in target_ids:
        hc = [r['flight_count'] for r in fh_rows if r['branch_id'] == b_id and r['flight_count'] > 0]
        nc = [r['flight_count'] for r in fn_rows if r['branch_id'] == b_id and r['flight_count'] > 0]
        if hc and nc:
            ah, an = sum(hc) / len(hc), sum(nc) / len(nc)
            f = an / ah
            flight_factor_map[b_id] = f
            flight_info_map[b_id]   = dict(avg_hist=round(ah, 1), avg_next=round(an, 1), factor=round(f, 2))
        else:
            flight_factor_map[b_id] = 1.0
            flight_info_map[b_id]   = None

    branch_map = {b['id']: dict(b) for b in branches}

    bucket = defaultdict(lambda: defaultdict(int))
    meta   = {}
    for r in raw:
        key = (r['bid'], r['fid'])
        bucket[key][r['mo']] += r['qty']
        meta[key] = (r['form_name'], r['unit'], r['unit_detail'])

    forecast_by_branch = defaultdict(list)
    for (b_id, f_id), monthly in bucket.items():
        vals     = [monthly.get(mo, 0) for mo in month_labels]
        total_6m = sum(vals)
        nonzero  = [v for v in vals if v > 0]
        avg_m    = total_6m / len(nonzero) if nonzero else 0

        r3 = sum(vals[3:]) / 3
        o3 = sum(vals[:3]) / 3
        if o3 > 0:
            trend_pct = (r3 - o3) / o3
        elif r3 > 0:
            trend_pct = 1.0
        else:
            trend_pct = 0.0

        if trend_pct > 0.15:
            trend_label, trend_icon, trend_factor = '증가', '↑', 1.15
        elif trend_pct < -0.15:
            trend_label, trend_icon, trend_factor = '감소', '↓', 0.9
        else:
            trend_label, trend_icon, trend_factor = '안정', '→', 1.0

        flight_factor = flight_factor_map.get(b_id, 1.0)
        cur_stock   = inv_map.get((b_id, f_id), 0)
        nq_est      = math.ceil(avg_m * 3 * trend_factor * flight_factor)
        recommended = max(0, nq_est - cur_stock)

        fname, unit, udesc = meta.get((b_id, f_id), ('', '', ''))
        forecast_by_branch[b_id].append(dict(
            form_name=fname, unit=unit, unit_detail=udesc,
            vals=vals, total_6m=total_6m,
            avg_monthly=round(avg_m, 1),
            trend_pct=round(trend_pct * 100),
            trend_label=trend_label, trend_icon=trend_icon,
            cur_stock=cur_stock,
            nq_est=nq_est,
            recommended=recommended,
        ))

    for b_id in forecast_by_branch:
        forecast_by_branch[b_id].sort(key=lambda x: x['recommended'], reverse=True)

    forecast_sections = [
        dict(branch_id=b_id,
             branch_code=branch_map[b_id]['code'],
             branch_name=branch_map[b_id]['name'],
             branch_type=branch_map[b_id]['type'],
             form_items=forecast_by_branch[b_id],
             col_sums=[sum(it['vals'][i] for it in forecast_by_branch[b_id]) for i in range(6)])
        for b_id in sorted(forecast_by_branch)
        if forecast_by_branch[b_id]
    ]

    conn.close()
    return render_template('forecast.html',
        forecast_sections=forecast_sections,
        month_labels=month_labels,
        branches=branches, bf=bf,
        today=today, cur_q=cur_q, next_q=next_q,
        nq_y=nq_y, nq_start_m=nq_start_m, nq_end_m=nq_end_m,
        is_qend=is_qend, flight_info_map=flight_info_map)


@app.route('/report/forecast/download')
@login_required
def forecast_download():
    T = _get_T()
    import math
    from datetime import date
    from collections import defaultdict

    conn  = get_db()
    today = date.today()
    role  = session.get('role')
    bid   = session.get('branch_id')
    bf    = request.args.get('branch_id', '')

    cur_q      = (today.month - 1) // 3 + 1
    next_q     = cur_q % 4 + 1
    nq_y       = today.year + (1 if next_q == 1 else 0)
    nq_start_m = (cur_q * 3) % 12 + 1

    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    if role != 'admin':
        target_ids = [bid] if bid else []
    elif bf:
        target_ids = [int(bf)]
    else:
        target_ids = [b['id'] for b in branches]

    if not target_ids:
        conn.close()
        flash(T('flash.no_data'), 'warning')
        return redirect(url_for('forecast'))

    id_str = ','.join(str(x) for x in target_ids)

    month_labels = []
    y, m = today.year, today.month - 1
    if m == 0: m, y = 12, y - 1
    for _ in range(6):
        month_labels.insert(0, f'{y}-{m:02d}')
        m -= 1
        if m == 0: m, y = 12, y - 1

    raw = conn.execute(f'''
        SELECT t.from_branch_id bid, f.id fid, f.name form_name, f.unit,
               COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM')) mo,
               SUM(t.quantity) qty
        FROM transactions t JOIN form_types f ON t.form_type_id=f.id
        WHERE t.type='OUT' AND COALESCE(t.is_cancelled, FALSE) = FALSE
          AND t.from_branch_id IN ({id_str})
          AND COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM'))
              BETWEEN TO_CHAR(CURRENT_DATE - INTERVAL '6 months', 'YYYY-MM')
                  AND TO_CHAR(CURRENT_DATE, 'YYYY-MM')
        GROUP BY t.from_branch_id, f.id, f.name, f.unit, COALESCE(t.period_month, TO_CHAR(t.created_at, 'YYYY-MM'))
    ''').fetchall()

    inv_map = {(r['branch_id'], r['form_type_id']): r['quantity']
               for r in conn.execute(
                   f'SELECT branch_id, form_type_id, quantity FROM inventory WHERE branch_id IN ({id_str})'
               ).fetchall()}

    # ── 운항편수 보정 인자 ────────────────────────────────────────────
    dl_nq_months = []
    for i in range(3):
        m_i, y_i = nq_start_m + i, nq_y
        if m_i > 12: m_i -= 12; y_i += 1
        dl_nq_months.append(f'{y_i}-{m_i:02d}')

    dl_hist_ms = "'" + "','".join(month_labels) + "'"
    dl_next_ms  = "'" + "','".join(dl_nq_months) + "'"
    dl_fh = conn.execute(f'''
        SELECT branch_id, flight_count FROM flight_schedule
        WHERE branch_id IN ({id_str}) AND year_month IN ({dl_hist_ms})
    ''').fetchall()
    dl_fn = conn.execute(f'''
        SELECT branch_id, flight_count FROM flight_schedule
        WHERE branch_id IN ({id_str}) AND year_month IN ({dl_next_ms})
    ''').fetchall()

    dl_flight_factor = {}
    for b_id in target_ids:
        hc = [r['flight_count'] for r in dl_fh if r['branch_id'] == b_id and r['flight_count'] > 0]
        nc = [r['flight_count'] for r in dl_fn if r['branch_id'] == b_id and r['flight_count'] > 0]
        if hc and nc:
            dl_flight_factor[b_id] = (sum(nc) / len(nc)) / (sum(hc) / len(hc))
        else:
            dl_flight_factor[b_id] = 1.0

    branch_map = {b['id']: dict(b) for b in branches}

    bucket = defaultdict(lambda: defaultdict(int))
    meta   = {}
    for r in raw:
        key = (r['bid'], r['fid'])
        bucket[key][r['mo']] += r['qty']
        meta[key] = (r['form_name'], r['unit'])

    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    is_admin = role == 'admin'
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f'{nq_y}년 Q{next_q} 신청 추정'
    hfill, hfont, halign = _make_header_style()
    bd = _border()

    headers = (['지점코드','지점명'] if is_admin else []) + \
              ['양식명','단위'] + [f'{mo}출고' for mo in month_labels] + \
              ['월평균','추세','현재재고','다음분기예상','권장신청수량']
    col_widths = ([10,14] if is_admin else []) + \
                 [34,8] + [10]*6 + [10,8,10,12,12]
    for col,(h,w) in enumerate(zip(headers,col_widths),1):
        c = ws.cell(row=1,column=col,value=h)
        c.fill,c.font,c.alignment = hfill,hfont,halign
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 22

    green_f = PatternFill('solid',fgColor='D1FAE5')
    yellow_f= PatternFill('solid',fgColor='FEF9C3')
    red_f   = PatternFill('solid',fgColor='FEE2E2')

    row_num = 2
    for b_id in sorted(bucket, key=lambda x: branch_map.get(x, {}).get('code', '')):
        b = branch_map.get(b_id, {})
        for (bb,fid),monthly in {k:v for k,v in bucket.items() if k[0]==b_id}.items():
            fname,unit = meta.get((bb,fid),('',''))
            vals   = [monthly.get(mo,0) for mo in month_labels]
            nonzero= [v for v in vals if v > 0]
            avg_m  = sum(vals)/len(nonzero) if nonzero else 0
            r3,o3  = sum(vals[3:])/3, sum(vals[:3])/3
            tp     = (r3-o3)/o3 if o3>0 else (1.0 if r3>0 else 0.0)
            tf     = 1.15 if tp>0.15 else (0.9 if tp<-0.15 else 1.0)
            tl     = '증가' if tp>0.15 else ('감소' if tp<-0.15 else '안정')
            cur_s  = inv_map.get((bb,fid),0)
            nq_est = math.ceil(avg_m * 3 * tf * dl_flight_factor.get(bb, 1.0))
            rec    = max(0, nq_est-cur_s)

            row_vals = ([b.get('code',''), b.get('name','')] if is_admin else []) + \
                       [fname, unit] + vals + \
                       [round(avg_m,1), tl, cur_s, nq_est, rec]
            fill = red_f if rec>5 else (yellow_f if rec>0 else green_f)
            for col,v in enumerate(row_vals,1):
                c = ws.cell(row=row_num,column=col,value=v)
                c.border = bd
                c.alignment = Alignment(vertical='center',
                    horizontal='center' if col>=(3+(2 if is_admin else 0)) else 'left')
            last_col = len(row_vals)
            ws.cell(row=row_num,column=last_col).fill = fill
            ws.row_dimensions[row_num].height = 16
            row_num += 1

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}1'
    conn.close()

    buf = BytesIO(); wb.save(buf); buf.seek(0)
    fname_dl = f'{nq_y}년_Q{next_q}_신청추정_{today.strftime("%Y%m%d")}.xlsx'
    return send_file(buf, as_attachment=True, download_name=fname_dl,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ── 운항편수 관리 ──────────────────────────────────────────────────────────────

@app.route('/flight-schedule', methods=['GET', 'POST'])
@login_required
def flight_schedule_view():
    from datetime import date
    conn    = get_db()
    role    = session.get('role')
    bid     = session.get('branch_id')
    today   = date.today()
    bf      = request.args.get('branch_id', '')
    ph      = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    # lazy migration: dom_count / intl_count 컬럼
    if USE_SQLITE:
        cols = [r[1] for r in conn.execute('PRAGMA table_info(flight_schedule)').fetchall()]
        if 'dom_count' not in cols:
            conn.execute('ALTER TABLE flight_schedule ADD COLUMN dom_count INTEGER NOT NULL DEFAULT 0')
        if 'intl_count' not in cols:
            conn.execute('ALTER TABLE flight_schedule ADD COLUMN intl_count INTEGER NOT NULL DEFAULT 0')
        conn.commit()
    else:
        conn.execute('ALTER TABLE flight_schedule ADD COLUMN IF NOT EXISTS dom_count INTEGER NOT NULL DEFAULT 0')
        conn.execute('ALTER TABLE flight_schedule ADD COLUMN IF NOT EXISTS intl_count INTEGER NOT NULL DEFAULT 0')
        conn.commit()

    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()

    if role == 'admin':
        view_bid = int(bf) if bf else (branches[0]['id'] if branches else None)
    else:
        view_bid = bid

    if request.method == 'POST':
        T = _get_T()
        post_bid   = int(request.form.get('branch_id', view_bid or 0))
        if role != 'admin' and post_bid != bid:
            flash(T('flash.no_permission'), 'danger')
            conn.close()
            return redirect(url_for('flight_schedule_view'))

        months      = request.form.getlist('month')
        dom_counts  = request.form.getlist('dom_count')
        intl_counts = request.form.getlist('intl_count')
        for mo, dc, ic in zip(months, dom_counts, intl_counts):
            try:
                d     = max(0, int(dc))  if dc.strip()  else 0
                i     = max(0, int(ic))  if ic.strip()  else 0
                total = d + i
                conn.execute(f'''
                    INSERT INTO flight_schedule
                        (branch_id, year_month, dom_count, intl_count, flight_count, updated_at)
                    VALUES ({ph},{ph},{ph},{ph},{ph},{now_sql})
                    ON CONFLICT (branch_id, year_month)
                    DO UPDATE SET dom_count=EXCLUDED.dom_count,
                                  intl_count=EXCLUDED.intl_count,
                                  flight_count=EXCLUDED.flight_count,
                                  updated_at={now_sql}
                ''', (post_bid, mo, d, i, total))
            except (ValueError, Exception):
                pass
        conn.commit()
        flash(T('flash.flights_saved'), 'success')
        conn.close()
        qs = f'?branch_id={post_bid}' if role == 'admin' else ''
        return redirect(url_for('flight_schedule_view') + qs)

    # 과거 3개월 + 현재월 + 미래 8개월 = 12개월 표시
    month_list = []
    y, m = today.year, today.month - 3
    for _ in range(12):
        if m <= 0: m += 12; y -= 1
        if m > 12: m -= 12; y += 1
        month_list.append(f'{y}-{m:02d}')
        m += 1

    existing = {}
    if view_bid:
        rows = conn.execute(
            f'SELECT year_month, dom_count, intl_count, flight_count FROM flight_schedule WHERE branch_id={ph}',
            (view_bid,)
        ).fetchall()
        existing = {
            r['year_month']: {
                'dom':   r['dom_count'],
                'intl':  r['intl_count'],
                'total': r['flight_count'],
            }
            for r in rows
        }

    conn.close()
    return render_template('flight_schedule.html',
        branches=branches, view_bid=view_bid,
        month_list=month_list, existing=existing,
        today_str=today.strftime('%Y-%m'), bf=bf)


@app.route('/api/stock')
@login_required
def api_stock():
    bid = request.args.get('branch_id')
    fid = request.args.get('form_type_id')
    conn = get_db()
    row = conn.execute(
        'SELECT quantity FROM inventory WHERE branch_id=%s AND form_type_id=%s',
        (bid, fid)
    ).fetchone()
    conn.close()
    return jsonify({'quantity': row['quantity'] if row else 0})


@app.route('/api/notifications/read', methods=['POST'])
@login_required
def mark_notifications_read():
    bid = session.get('branch_id')
    if bid:
        conn = get_db()
        conn.execute(
            'UPDATE notifications SET is_read=1 WHERE branch_id=%s AND is_read=0', (bid,)
        )
        conn.commit()
        conn.close()
    return jsonify({'ok': True})


# ── 카탈로그 관련 헬퍼 ────────────────────────────────────────────────────────

def _seed_catalog_defs(conn):
    """CATALOG_ITEMS를 catalog_defs에 시딩.
    name/cat/sub_desc/sort_order는 코드 기준으로 갱신.
    img는 관리자가 이미지를 업로드한 경우(img_data != '')엔 유지,
    업로드 이미지가 없는 경우에만 코드 기준값으로 갱신."""
    # user_deleted 컬럼이 존재하는지 확인 후 ON CONFLICT 조건 결정
    try:
        conn.execute('SELECT user_deleted FROM catalog_defs LIMIT 1')
        has_user_deleted = True
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        has_user_deleted = False

    for item in CATALOG_ITEMS:
        if has_user_deleted:
            sql = (
                'INSERT INTO catalog_defs (code, img, name, cat, sub_desc, sort_order) '
                'VALUES (%s, %s, %s, %s, %s, %s) '
                'ON CONFLICT (code) DO UPDATE SET '
                '  img=CASE WHEN COALESCE(catalog_defs.img_data,\'\')=\'\' THEN EXCLUDED.img ELSE catalog_defs.img END, '
                '  sort_order=EXCLUDED.sort_order '
                'WHERE catalog_defs.user_deleted IS NOT TRUE'
            )
        else:
            sql = (
                'INSERT INTO catalog_defs (code, img, name, cat, sub_desc, sort_order) '
                'VALUES (%s, %s, %s, %s, %s, %s) '
                'ON CONFLICT (code) DO UPDATE SET '
                '  img=CASE WHEN COALESCE(catalog_defs.img_data,\'\')=\'\' THEN EXCLUDED.img ELSE catalog_defs.img END, '
                '  sort_order=EXCLUDED.sort_order'
            )
        conn.execute(sql, (item['code'], item['img'], item['name'], item['cat'],
                           item.get('sub_desc', ''), item.get('sort', 0)))
    conn.commit()


def _warm_img_tmp_cache_bg():
    """백그라운드 스레드에서 DB img_data를 /tmp에 일괄 저장.
    페이지 응답을 블로킹하지 않고, 이미지 요청이 들어오기 전에 /tmp를 미리 채움."""
    global _img_tmp_warmed
    if _img_tmp_warmed or USE_SQLITE:
        return
    import base64 as _b64, psycopg2 as _pg2
    try:
        _conn = _DB(_pg2.connect(**_PG))
        os.makedirs(_TMP_IMG_DIR, exist_ok=True)
        rows = _conn.execute(
            "SELECT img, img_data FROM catalog_defs "
            "WHERE img_data IS NOT NULL AND img_data != ''"
        ).fetchall()
        for row in rows:
            tmp_path = os.path.join(_TMP_IMG_DIR, row['img'] + '.png')
            if not os.path.isfile(tmp_path):
                try:
                    with open(tmp_path, 'wb') as _f:
                        _f.write(_b64.b64decode(row['img_data']))
                except Exception:
                    pass
        _conn.close()
        _img_tmp_warmed = True
    except Exception as _e:
        print(f'[warm_img_cache_bg] {_e}')


def _catalog_img_ver():
    """img_data 변경 시 localStorage 캐시를 깨기 위한 버전 해시."""
    try:
        conn = get_db()
        r = conn.execute(
            "SELECT COUNT(*) AS cnt, "
            "SUM(CASE WHEN img_data IS NOT NULL AND img_data != '' THEN 1 ELSE 0 END) AS custom_cnt, "
            "MAX(LENGTH(COALESCE(img_data,''))) AS max_len "
            "FROM catalog_defs"
        ).fetchone()
        conn.close()
        if r:
            return abs(hash((r['cnt'], r['custom_cnt'], r['max_len']))) % 10000000
    except Exception:
        pass
    return 0


def _invalidate_catalog_cache():
    pass  # 캐시 제거됨 — 매 요청 DB 직접 조회로 다중 인스턴스 정합성 보장


def _fast_schema_check(conn):
    """cold start에서 DDL 쿼리 5개 대신 SELECT 1개로 스키마 확인 (~150ms 절약).
    테이블/컬럼 존재 시 즉시 반환; 없을 때만 전체 DDL 실행 (첫 배포 시 1회)."""
    global _catalog_table_ready, _user_deleted_migrated
    if _catalog_table_ready and _user_deleted_migrated:
        return
    if USE_SQLITE:
        _catalog_table_ready = True
        _user_deleted_migrated = True
        return
    try:
        conn.execute("SELECT code, user_deleted FROM catalog_defs LIMIT 0")
        _catalog_table_ready  = True
        _user_deleted_migrated = True
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        _ensure_catalog_table()
        _ensure_user_deleted_col()


def _parse_custom_fields(raw):
    """관리자가 입력한 커스텀 요청 필드(JSON 배열) 검증/정리.
    형식이 맞지 않는 값은 모두 걸러내고, 비정상 입력 전체는 빈 배열로 처리."""
    import json
    if not raw:
        return '[]'
    try:
        fields = json.loads(raw)
        if not isinstance(fields, list):
            return '[]'
        cleaned = []
        for f in fields:
            if not isinstance(f, dict):
                continue
            label = str(f.get('label', '')).strip()
            ftype = f.get('type')
            if not label or ftype not in ('checkbox', 'text'):
                continue
            item = {'label': label, 'type': ftype}
            if ftype == 'checkbox':
                opts = [str(o).strip() for o in (f.get('options') or []) if str(o).strip()]
                if not opts:
                    continue
                item['options'] = opts
            cleaned.append(item)
        return json.dumps(cleaned, ensure_ascii=False)
    except Exception:
        return '[]'


def _set_item_custom_fields(conn, item_code, custom_fields_json):
    """카탈로그 아이템의 커스텀 요청 필드 정의를 catalog_item_fields에 upsert.
    catalog_defs와 별도 테이블이라 락 경합 없이 안전하게 갱신 가능."""
    ph = '%s' if not USE_SQLITE else '?'
    try:
        if USE_SQLITE:
            conn.execute(
                'INSERT INTO catalog_item_fields (item_code, custom_fields) VALUES (?,?) '
                'ON CONFLICT(item_code) DO UPDATE SET custom_fields=excluded.custom_fields',
                (item_code, custom_fields_json)
            )
        else:
            conn.execute(
                'INSERT INTO catalog_item_fields (item_code, custom_fields) VALUES (%s,%s) '
                'ON CONFLICT(item_code) DO UPDATE SET custom_fields=EXCLUDED.custom_fields',
                (item_code, custom_fields_json)
            )
        conn.commit()
    except Exception as _e:
        conn.rollback()
        print(f'[set_item_custom_fields] {_e}')


CATALOG_CUSTOM_CATS = ('X-Banner', '스탠션')
REQ_OPT_KEYS = ('lang', 'image', 'text')   # 요청언어 / 시안 이미지 / 요청 문구


def _parse_req_options(raw, cat=''):
    """아이템별 '신청 시 노출 항목' 설정(JSON) → {'lang','image','text': bool}.
    설정이 없으면 기존 동작 유지: X-Banner/스탠션은 모두 노출, 그 외는 모두 숨김."""
    import json
    default = cat in CATALOG_CUSTOM_CATS
    opts = {k: default for k in REQ_OPT_KEYS}
    if raw:
        try:
            d = json.loads(raw) if isinstance(raw, str) else raw
            if isinstance(d, dict):
                for k in REQ_OPT_KEYS:
                    if k in d:
                        opts[k] = bool(d[k])
        except Exception:
            pass
    return opts


def _set_item_req_options(conn, item_code, options_raw):
    """아이템별 '신청 시 노출 항목' 설정을 catalog_item_options에 upsert."""
    import json
    if options_raw is None:
        return
    try:
        d = json.loads(options_raw) if options_raw else {}
    except Exception:
        d = {}
    if not isinstance(d, dict):
        d = {}
    val = json.dumps({k: bool(d.get(k)) for k in REQ_OPT_KEYS})
    try:
        if USE_SQLITE:
            conn.execute(
                'INSERT INTO catalog_item_options (item_code, options) VALUES (?,?) '
                'ON CONFLICT(item_code) DO UPDATE SET options=excluded.options',
                (item_code, val)
            )
        else:
            conn.execute(
                'INSERT INTO catalog_item_options (item_code, options) VALUES (%s,%s) '
                'ON CONFLICT(item_code) DO UPDATE SET options=EXCLUDED.options',
                (item_code, val)
            )
        conn.commit()
    except Exception as _e:
        conn.rollback()
        print(f'[set_item_req_options] {_e}')


def _get_item_req_options(conn, item_code, cat=''):
    ph = '%s' if not USE_SQLITE else '?'
    try:
        row = conn.execute(
            f'SELECT options FROM catalog_item_options WHERE item_code={ph}', (item_code,)
        ).fetchone()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        row = None
    return _parse_req_options(row['options'] if row else '', cat)


def _attach_custom_answers(items):
    """catalog_request_items 행들의 custom_fields_answer(JSON) 문자열을 dict로 파싱해 붙여줌."""
    import json
    for it in items:
        raw = it.get('custom_fields_answer')
        try:
            it['custom_fields_answer_parsed'] = json.loads(raw) if raw else {}
        except Exception:
            it['custom_fields_answer_parsed'] = {}
    return items


def _get_catalog_items(conn):
    """DB에서 카탈로그 아이템 목록 로드 (CAT_ORDER + sort_order 기준 정렬)."""
    try:
        rows = conn.execute(
            "SELECT cd.code, cd.img, cd.name, cd.cat, cd.sub_desc, cd.sort_order, "
            "COALESCE(cif.custom_fields, '') AS custom_fields, "
            "COALESCE(cio.options, '') AS req_options_raw, "
            "COALESCE(cip.unit_price, 0) AS unit_price, "
            "CASE WHEN COALESCE(cd.img_data,'')!='' THEN 1 ELSE 0 END AS is_custom "
            'FROM catalog_defs cd '
            'LEFT JOIN catalog_item_fields cif ON cif.item_code = cd.code '
            'LEFT JOIN catalog_item_options cio ON cio.item_code = cd.code '
            'LEFT JOIN catalog_item_prices cip ON cip.item_code = cd.code '
            'WHERE cd.user_deleted IS NOT TRUE'
        ).fetchall()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        rows = conn.execute(
            "SELECT code, img, name, cat, sub_desc, sort_order, "
            "CASE WHEN COALESCE(img_data,'')!='' THEN 1 ELSE 0 END AS is_custom "
            'FROM catalog_defs'
        ).fetchall()
    import json as _json
    items = [dict(r) for r in rows]
    for it in items:
        it['req_options'] = _json.dumps(_parse_req_options(it.pop('req_options_raw', ''), it.get('cat', '')))
    cat_idx = {cat: i for i, cat in enumerate(CAT_ORDER)}
    items.sort(key=lambda x: (cat_idx.get(x['cat'], 999), x.get('sort_order', 0)))
    return items


def _get_cat_groups(conn, items=None):
    """카탈로그 아이템을 cat 별로 그룹화 (CAT_ORDER 정렬). {cat: [items]} OrderedDict 반환."""
    from collections import OrderedDict
    if items is None:
        items = _get_catalog_items(conn)
    groups = OrderedDict()
    for cat in CAT_ORDER:
        groups[cat] = []
    for item in items:
        cat = item['cat']
        if cat not in groups:
            groups[cat] = []
        groups[cat].append(item)
    return OrderedDict((k, v) for k, v in groups.items() if v)


# ── 사용자 관리 (관리자 전용) ─────────────────────────────────────────────────

def _ensure_user_deleted_col():
    """catalog_defs.user_deleted 컬럼 마이그레이션. _catalog_table_ready와 독립적으로 실행."""
    global _user_deleted_migrated
    if _user_deleted_migrated or USE_SQLITE:
        return
    _conn = None
    try:
        import psycopg2 as _pg2
        _conn = _pg2.connect(**_PG)
        _conn.autocommit = True
        cur = _conn.cursor()
        cur.execute(
            "ALTER TABLE catalog_defs ADD COLUMN IF NOT EXISTS user_deleted BOOLEAN NOT NULL DEFAULT FALSE"
        )
    except Exception as _e:
        print(f'[ensure_user_deleted_col] {_e}')
    finally:
        # 성공/실패 무관하게 반드시 닫음 (연결 풀 누수 방지)
        if _conn is not None:
            try:
                _conn.close()
            except Exception:
                pass
        # 재시도 루프 방지 — 실패해도 폴백 쿼리가 처리함
        _user_deleted_migrated = True


def _ensure_catalog_table():
    """catalog_branch_items + catalog_defs 테이블 보장 및 시딩.
    warm 인스턴스에서는 플래그로 DDL 재실행을 건너뜀."""
    global _catalog_table_ready
    if _catalog_table_ready:
        return
    if USE_SQLITE:
        # SQLite는 init_db에서 이미 생성됨 — 시딩만 확인
        try:
            conn = get_db()
            cnt = conn.execute('SELECT COUNT(*) AS cnt FROM catalog_defs').fetchone()['cnt']
            if cnt == 0:
                _seed_catalog_defs(conn)
            _catalog_table_ready = True
        except Exception as _e:
            print(f'[ensure_catalog_table/sqlite] {_e}')
        return
    try:
        conn = get_db()
        # 다른 요청이 같은 테이블에 락을 잡고 있을 때 DDL이 응답 없이 무한정
        # 대기하는 것을 방지 — 락을 못 잡으면 몇 초 내로 실패하고 다음 콜드
        # 스타트(또는 재시도)에서 다시 시도하도록 함
        try:
            conn.execute("SET lock_timeout = '5s'")
        except Exception:
            pass
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_branch_items (
                id         SERIAL PRIMARY KEY,
                branch_id  INTEGER NOT NULL REFERENCES branches(id),
                item_code  TEXT NOT NULL,
                quantity   INTEGER DEFAULT 1,
                updated_at TIMESTAMP DEFAULT NOW(),
                UNIQUE(branch_id, item_code)
            )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_defs (
                code       TEXT PRIMARY KEY,
                img        TEXT NOT NULL,
                name       TEXT NOT NULL,
                cat        TEXT NOT NULL,
                sub_desc   TEXT NOT NULL DEFAULT '',
                sort_order INTEGER NOT NULL DEFAULT 0,
                img_data   TEXT DEFAULT ''
            )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_requests (
                id            SERIAL PRIMARY KEY,
                branch_id     INTEGER NOT NULL REFERENCES branches(id),
                status        TEXT NOT NULL DEFAULT 'draft',
                notes         TEXT DEFAULT '',
                reject_reason TEXT DEFAULT '',
                created_at    TIMESTAMP DEFAULT NOW(),
                updated_at    TIMESTAMP DEFAULT NOW()
            )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_request_items (
                id              SERIAL PRIMARY KEY,
                request_id      INTEGER NOT NULL REFERENCES catalog_requests(id),
                item_code       TEXT NOT NULL,
                quantity        INTEGER DEFAULT 1,
                custom_img_data TEXT DEFAULT '',
                custom_text     TEXT DEFAULT '',
                item_name       TEXT DEFAULT '',
                item_cat        TEXT DEFAULT '',
                request_reason  TEXT DEFAULT '',
                UNIQUE(request_id, item_code)
            )
        ''')
        conn.execute('ALTER TABLE catalog_request_items ADD COLUMN IF NOT EXISTS item_name TEXT DEFAULT \'\'')
        conn.execute('ALTER TABLE catalog_request_items ADD COLUMN IF NOT EXISTS item_cat  TEXT DEFAULT \'\'')
        conn.execute('ALTER TABLE catalog_request_items ADD COLUMN IF NOT EXISTS item_status TEXT DEFAULT \'pending\'')
        conn.execute('ALTER TABLE catalog_request_items ADD COLUMN IF NOT EXISTS item_reject_reason TEXT DEFAULT \'\'')
        conn.execute('ALTER TABLE catalog_request_items ADD COLUMN IF NOT EXISTS request_reason TEXT DEFAULT \'\'')
        conn.execute('ALTER TABLE catalog_request_items ADD COLUMN IF NOT EXISTS request_lang TEXT DEFAULT \'\'')
        conn.execute('ALTER TABLE catalog_defs ADD COLUMN IF NOT EXISTS user_deleted BOOLEAN NOT NULL DEFAULT FALSE')
        # catalog_defs/catalog_request_items는 트래픽이 많아 ALTER TABLE이 락 경합으로
        # 실패하기 쉬움 — 커스텀 필드 정의/답변은 별도 테이블에 저장(기존 테이블에 락 불필요)
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_item_fields (
                item_code     TEXT PRIMARY KEY,
                custom_fields TEXT NOT NULL DEFAULT ''
            )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_item_options (
                    item_code TEXT PRIMARY KEY,
                    options   TEXT NOT NULL DEFAULT ''
                )
        ''')
        conn.execute('''
            CREATE TABLE IF NOT EXISTS catalog_request_item_fields (
                request_item_id      INTEGER PRIMARY KEY,
                custom_fields_answer TEXT NOT NULL DEFAULT ''
            )
        ''')
        conn.commit()
        cnt = conn.execute('SELECT COUNT(*) AS cnt FROM catalog_defs').fetchone()['cnt']
        if cnt == 0:
            _seed_catalog_defs(conn)
        _catalog_table_ready = True
    except Exception as _e:
        print(f'[ensure_catalog_table] {_e}')
        try:
            conn.rollback()
        except Exception:
            pass


@app.route('/catalog')
@login_required
def catalog():
    bid  = session.get('branch_id')
    role = session.get('role')

    conn = get_db()

    # cold start 스키마 확인 — DDL 5개 대신 SELECT 1개
    if not (_catalog_table_ready and _user_deleted_migrated):
        _fast_schema_check(conn)

    # 관리자만 지점 목록 필요
    branches = []
    if role == 'admin':
        branches = conn.execute(
            'SELECT id, code, name, type FROM branches ORDER BY type, code'
        ).fetchall()

    my_items = {}
    cart_cnt = 0
    if bid:
        # 데드락 발생 시 최대 2회 재시도
        for _attempt in range(3):
            try:
                combined = conn.execute(
                    'SELECT cbi.item_code, cbi.quantity, cc.cart_cnt'
                    ' FROM (SELECT COUNT(*) AS cart_cnt'
                    '       FROM catalog_request_items ri'
                    '       JOIN catalog_requests r ON r.id=ri.request_id'
                    '       WHERE r.branch_id=%s AND r.status=%s) cc'
                    ' LEFT JOIN catalog_branch_items cbi ON cbi.branch_id=%s',
                    (bid, 'draft', bid)
                ).fetchall()
                break
            except Exception as _e:
                if 'deadlock' in str(_e).lower() and _attempt < 2:
                    try: conn.rollback()
                    except Exception: pass
                    _time.sleep(0.3 * (_attempt + 1))
                    continue
                raise
        else:
            combined = []
        cart_cnt = combined[0]['cart_cnt'] if combined else 0
        my_items = {r['item_code']: r['quantity'] for r in combined if r['item_code'] is not None}

    catalog_items = _get_catalog_items(conn)
    cat_groups    = _get_cat_groups(None, items=catalog_items)
    conn.close()

    if not _img_tmp_warmed and not USE_SQLITE:
        import threading
        threading.Thread(target=_warm_img_tmp_cache_bg, daemon=True).start()

    period_ctx = _build_catalog_period_ctx(bid)
    is_period_active = bool(period_ctx and period_ctx.get('is_enabled') and period_ctx.get('in_range') and period_ctx.get('eligible'))
    return render_template('catalog.html',
        catalog_items=catalog_items,
        cat_groups=cat_groups,
        cat_order=CAT_ORDER,
        my_items=my_items,
        branches=branches,
        cart_cnt=cart_cnt,
        custom_cats=['X-Banner', '스탠션'],
        period=period_ctx,
        is_period_active=is_period_active,
    )


@app.route('/catalog/imgs')
@login_required
def catalog_imgs():
    """카탈로그 이미지 URL 맵 반환. 커스텀 업로드만 base64, 나머지는 정적 URL."""
    import base64 as _b64
    _ensure_catalog_table()
    conn = get_db()
    try:
        rows = conn.execute(
            "SELECT img, img_data FROM catalog_defs WHERE user_deleted IS NOT TRUE"
        ).fetchall()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        rows = conn.execute("SELECT img, img_data FROM catalog_defs").fetchall()
    conn.close()
    data = {}
    for r in rows:
        if r['img_data']:
            data[r['img']] = 'data:image/png;base64,' + r['img_data']
        else:
            data[r['img']] = '/static/item_images/' + r['img'] + '.png'
    resp = jsonify(data)
    resp.headers['Cache-Control'] = 'public, max-age=3600'
    return resp


@app.route('/catalog/banner-editor')
@login_required
def catalog_banner_editor():
    """배너/스탠션 디자인 편집기 — 새 탭에서 열리고 결과를 localStorage로 전달."""
    item_code = request.args.get('item_code', '')
    item_name = request.args.get('item_name', '')
    item_cat  = request.args.get('item_cat', '')
    return render_template('catalog_banner_editor.html',
        item_code=item_code, item_name=item_name, item_cat=item_cat)


# ── 카탈로그 신청 헬퍼 ────────────────────────────────────────────────────────

def _get_or_create_draft(conn, branch_id):
    """branch_id의 현재 draft 요청을 반환하거나 새로 생성."""
    ph = '%s' if not USE_SQLITE else '?'
    row = conn.execute(
        f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
        (branch_id, 'draft')
    ).fetchone()
    if row:
        return row['id']
    conn.execute(
        f'INSERT INTO catalog_requests (branch_id, status) VALUES ({ph},{ph})',
        (branch_id, 'draft')
    )
    conn.commit()
    return conn.execute(
        f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
        (branch_id, 'draft')
    ).fetchone()['id']


def _cart_count(conn, branch_id):
    """현재 draft 장바구니 아이템 수."""
    ph = '%s' if not USE_SQLITE else '?'
    row = conn.execute(
        f'SELECT COUNT(*) AS cnt FROM catalog_request_items ri '
        f'JOIN catalog_requests r ON r.id=ri.request_id '
        f'WHERE r.branch_id={ph} AND r.status={ph}',
        (branch_id, 'draft')
    ).fetchone()
    return row['cnt'] if row else 0


# ── 카탈로그 신청: 장바구니 업데이트 (AJAX) ──────────────────────────────────

@app.route('/catalog/cart/update', methods=['POST'])
@login_required
def catalog_cart_update():
    T = _get_T()
    _ensure_catalog_table()
    bid  = session.get('branch_id')
    role = session.get('role')
    data = request.get_json(silent=True) or {}

    target_bid = int(data.get('branch_id', bid or 0)) if role == 'admin' else bid
    if not target_bid:
        return jsonify({'ok': False, 'msg': T('flash.no_branch_info')}), 400

    item_code      = (data.get('item_code') or '').strip()
    qty            = max(0, int(data.get('quantity', 1) or 1))
    custom_img     = (data.get('custom_img_data') or '').strip()
    custom_text    = (data.get('custom_text') or '').strip()
    item_name      = (data.get('item_name') or '').strip()
    item_cat       = (data.get('item_cat') or '').strip()
    request_reason = (data.get('request_reason') or '').strip()
    request_lang   = (data.get('request_lang') or '').strip()
    action         = data.get('action', 'add')   # add | remove | clear

    custom_answers_raw = data.get('custom_fields_answer') or {}
    custom_fields_answer = {}
    if isinstance(custom_answers_raw, dict):
        for k, v in custom_answers_raw.items():
            custom_fields_answer[str(k).strip()] = str(v).strip()

    # 신청 기간 외 장바구니 추가 차단 (remove/clear는 허용, admin 제외)
    if action in ('add', 'set_qty', 'set_reason') and role != 'admin' and not _get_active_catalog_period(target_bid):
        return jsonify({'ok': False, 'msg': _get_T()('srv.cat_not_period')}), 403

    # 모든 아이템은 요청사유 필수
    if action == 'add' and qty > 0 and not request_reason:
        return jsonify({'ok': False, 'msg': _get_T()('catreq.reason_prompt')}), 400

    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'

    # 장바구니 화면: 수량만 변경 / 요청사유만 입력·수정 (기존 커스텀 이미지·문구·언어 등은 보존)
    if action in ('set_qty', 'set_reason'):
        if action == 'set_reason' and not request_reason:
            conn.close()
            return jsonify({'ok': False, 'msg': _get_T()('catreq.reason_prompt')}), 400
        req_row = conn.execute(
            f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
            (target_bid, 'draft')
        ).fetchone()
        if req_row and item_code:
            if action == 'set_qty':
                conn.execute(
                    f'UPDATE catalog_request_items SET quantity={ph} WHERE request_id={ph} AND item_code={ph}',
                    (max(1, qty), req_row['id'], item_code)
                )
            else:
                conn.execute(
                    f'UPDATE catalog_request_items SET request_reason={ph} WHERE request_id={ph} AND item_code={ph}',
                    (request_reason, req_row['id'], item_code)
                )
            conn.commit()
        cnt = _cart_count(conn, target_bid)
        conn.close()
        return jsonify({'ok': True, 'cart_count': cnt})

    # 요청언어 노출 아이템(신규 추가 포함)은 요청언어 필수
    if action == 'add' and qty > 0 and item_code and not request_lang:
        if item_code.startswith('_new_'):
            _need_lang = True
        else:
            _cat_row = conn.execute(f'SELECT cat FROM catalog_defs WHERE code={ph}', (item_code,)).fetchone()
            _need_lang = _get_item_req_options(conn, item_code, _cat_row['cat'] if _cat_row else item_cat)['lang']
        if _need_lang:
            conn.close()
            return jsonify({'ok': False, 'msg': _get_T()('srv.cat_lang_req')}), 400

    # 아이템에 등록된 커스텀 요청 필드는 전부 필수 — 서버에서도 재검증
    if action not in ('remove', 'clear') and qty > 0 and item_code:
        import json as _json
        try:
            item_row = conn.execute(
                f'SELECT custom_fields FROM catalog_item_fields WHERE item_code={ph}', (item_code,)
            ).fetchone()
        except Exception:
            item_row = None
        if item_row and item_row['custom_fields']:
            try:
                field_defs = _json.loads(item_row['custom_fields'])
            except Exception:
                field_defs = []
            for fld in field_defs:
                label = fld.get('label', '')
                if label and not custom_fields_answer.get(label):
                    conn.close()
                    return jsonify({'ok': False, 'msg': _get_T()('srv.cat_field_req').format(label=label)}), 400

    if action == 'clear':
        req_row = conn.execute(
            f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
            (target_bid, 'draft')
        ).fetchone()
        if req_row:
            conn.execute(f'DELETE FROM catalog_request_items WHERE request_id={ph}', (req_row['id'],))
            conn.execute(f'DELETE FROM catalog_requests WHERE id={ph}', (req_row['id'],))
            conn.commit()
        conn.close()
        return jsonify({'ok': True, 'cart_count': 0})

    if not item_code:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.no_item_code')}), 400

    if action == 'remove' or qty == 0:
        req_row = conn.execute(
            f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
            (target_bid, 'draft')
        ).fetchone()
        if req_row:
            conn.execute(
                f'DELETE FROM catalog_request_items WHERE request_id={ph} AND item_code={ph}',
                (req_row['id'], item_code)
            )
            conn.commit()
    else:
        req_id = _get_or_create_draft(conn, target_bid)
        import json as _json
        custom_fields_answer_json = _json.dumps(custom_fields_answer, ensure_ascii=False) if custom_fields_answer else ''
        if USE_SQLITE:
            conn.execute('''
                INSERT INTO catalog_request_items
                    (request_id,item_code,quantity,custom_img_data,custom_text,item_name,item_cat,request_reason,request_lang)
                VALUES (?,?,?,?,?,?,?,?,?)
                ON CONFLICT(request_id,item_code) DO UPDATE
                SET quantity=excluded.quantity, custom_img_data=excluded.custom_img_data,
                    custom_text=excluded.custom_text, item_name=excluded.item_name,
                    item_cat=excluded.item_cat, request_reason=excluded.request_reason,
                    request_lang=excluded.request_lang
            ''', (req_id, item_code, qty, custom_img, custom_text, item_name, item_cat, request_reason, request_lang))
        else:
            conn.execute('''
                INSERT INTO catalog_request_items
                    (request_id,item_code,quantity,custom_img_data,custom_text,item_name,item_cat,request_reason,request_lang)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                ON CONFLICT(request_id,item_code) DO UPDATE
                SET quantity=EXCLUDED.quantity, custom_img_data=EXCLUDED.custom_img_data,
                    custom_text=EXCLUDED.custom_text, item_name=EXCLUDED.item_name,
                    item_cat=EXCLUDED.item_cat, request_reason=EXCLUDED.request_reason,
                    request_lang=EXCLUDED.request_lang
            ''', (req_id, item_code, qty, custom_img, custom_text, item_name, item_cat, request_reason, request_lang))
        conn.commit()
        ri_row = conn.execute(
            f'SELECT id FROM catalog_request_items WHERE request_id={ph} AND item_code={ph}',
            (req_id, item_code)
        ).fetchone()
        if ri_row:
            try:
                if USE_SQLITE:
                    conn.execute(
                        'INSERT INTO catalog_request_item_fields (request_item_id, custom_fields_answer) VALUES (?,?) '
                        'ON CONFLICT(request_item_id) DO UPDATE SET custom_fields_answer=excluded.custom_fields_answer',
                        (ri_row['id'], custom_fields_answer_json)
                    )
                else:
                    conn.execute(
                        'INSERT INTO catalog_request_item_fields (request_item_id, custom_fields_answer) VALUES (%s,%s) '
                        'ON CONFLICT(request_item_id) DO UPDATE SET custom_fields_answer=EXCLUDED.custom_fields_answer',
                        (ri_row['id'], custom_fields_answer_json)
                    )
                conn.commit()
            except Exception as _e:
                conn.rollback()
                print(f'[cart_update/custom_fields_answer] {_e}')

    cnt = _cart_count(conn, target_bid)
    conn.close()
    return jsonify({'ok': True, 'cart_count': cnt})


# ── 카탈로그 신청: 장바구니 조회 ──────────────────────────────────────────────

@app.route('/catalog/cart')
@login_required
def catalog_cart():
    _ensure_catalog_table()
    bid  = session.get('branch_id')
    role = session.get('role')
    target_bid = int(request.args.get('branch_id', bid or 0)) if role == 'admin' else bid
    if not target_bid:
        return render_template('catalog_request.html',
            cart_items=[], branches=[], target_bid=None,
            catalog_items=[], custom_cats=['X-Banner','스탠션'])

    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    req_row = conn.execute(
        f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
        (target_bid, 'draft')
    ).fetchone()

    cart_items = []
    if req_row:
        rows = conn.execute(
            f'SELECT ri.*, COALESCE(cd.name, ri.item_name) AS name, '
            f'COALESCE(cd.cat, ri.item_cat) AS cat, cd.img, crif.custom_fields_answer '
            f'FROM catalog_request_items ri '
            f'LEFT JOIN catalog_defs cd ON cd.code=ri.item_code '
            f'LEFT JOIN catalog_request_item_fields crif ON crif.request_item_id=ri.id '
            f'WHERE ri.request_id={ph}',
            (req_row['id'],)
        ).fetchall()
        cart_items = _attach_custom_answers([dict(r) for r in rows])

    branches = conn.execute('SELECT id,code,name FROM branches ORDER BY type,code').fetchall()
    catalog_items = _get_catalog_items(conn)
    conn.close()

    period_ctx = _build_catalog_period_ctx(target_bid)
    is_period_active = bool(period_ctx and period_ctx.get('is_enabled') and period_ctx.get('in_range') and period_ctx.get('eligible'))
    return render_template('catalog_request.html',
        cart_items=cart_items,
        branches=branches,
        target_bid=target_bid,
        catalog_items=catalog_items,
        custom_cats=['X-Banner', '스탠션'],
        period=period_ctx,
        is_period_active=is_period_active,
    )


# ── 카탈로그 신청: 제출 ────────────────────────────────────────────────────────

@app.route('/catalog/request/submit', methods=['POST'])
@login_required
def catalog_request_submit():
    T = _get_T()
    _ensure_catalog_table()
    bid  = session.get('branch_id')
    role = session.get('role')
    data = request.get_json(silent=True) or {}
    target_bid = int(data.get('branch_id', bid or 0)) if role == 'admin' else bid
    notes = (data.get('notes') or '').strip()

    if not target_bid:
        return jsonify({'ok': False, 'msg': T('flash.no_branch_info')}), 400

    # 신청 기간 체크 (admin 제외)
    if role != 'admin' and not _get_active_catalog_period(target_bid):
        return jsonify({'ok': False, 'msg': _get_T()('srv.cat_not_period')}), 403

    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    req_row = conn.execute(
        f'SELECT id FROM catalog_requests WHERE branch_id={ph} AND status={ph}',
        (target_bid, 'draft')
    ).fetchone()
    if not req_row:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.cart_empty')}), 400

    all_codes = [r['item_code'] for r in conn.execute(
        f'SELECT item_code FROM catalog_request_items WHERE request_id={ph}',
        (req_row['id'],)
    ).fetchall()]
    if not all_codes:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.cart_no_items')}), 400

    item_codes = data.get('item_codes')
    selected = [c for c in item_codes if c in all_codes] if item_codes else all_codes
    if not selected:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.cart_no_items')}), 400

    # 요청사유 미입력 항목이 있으면 제출 차단 (사유 필수화 이전에 담긴 항목 대비)
    sel_ph = ','.join([ph] * len(selected))
    missing = conn.execute(
        f"SELECT COALESCE(cd.name, NULLIF(ri.item_name, ''), ri.item_code) AS nm "
        f"FROM catalog_request_items ri LEFT JOIN catalog_defs cd ON cd.code=ri.item_code "
        f"WHERE ri.request_id={ph} AND ri.item_code IN ({sel_ph}) "
        f"AND (ri.request_reason IS NULL OR TRIM(ri.request_reason)='')",
        (req_row['id'], *selected)
    ).fetchall()
    if missing:
        conn.close()
        names = ', '.join(r['nm'] for r in missing[:5]) + (' 외' if len(missing) > 5 else '')
        return jsonify({'ok': False, 'msg': _get_T()('srv.cat_reason_missing').format(names=names)}), 400

    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    if len(selected) == len(all_codes):
        # 전체 제출 — 기존 draft를 그대로 pending으로 전환
        submit_req_id = req_row['id']
        conn.execute(
            f"UPDATE catalog_requests SET status={ph}, notes={ph}, updated_at={now_sql} WHERE id={ph}",
            ('pending', notes, submit_req_id)
        )
    else:
        # 부분 제출 — 선택 항목만 새 신청서로 분리, 나머지는 장바구니(draft)에 유지
        if USE_SQLITE:
            cur = conn.execute(
                f"INSERT INTO catalog_requests (branch_id, status, notes) VALUES ({ph},'pending',{ph})",
                (target_bid, notes)
            )
            submit_req_id = cur.lastrowid
        else:
            submit_req_id = conn.execute(
                "INSERT INTO catalog_requests (branch_id, status, notes) VALUES (%s,'pending',%s) RETURNING id",
                (target_bid, notes)
            ).fetchone()['id']
        placeholders = ','.join([ph] * len(selected))
        conn.execute(
            f"UPDATE catalog_request_items SET request_id={ph} "
            f"WHERE request_id={ph} AND item_code IN ({placeholders})",
            (submit_req_id, req_row['id'], *selected)
        )

    # 핵심 제출 처리(신청서 상태 전환)를 알림 로직과 별도로 즉시 커밋 —
    # 알림 조회/삽입에서 예외가 나더라도 이미 접수된 신청이 롤백되지 않도록 함.
    conn.commit()

    # 커밋 직후 재조회로 실제 반영 여부 확인 (원인불명의 무반응 신고 대응용 안전장치)
    verify_row = conn.execute(
        f"SELECT status FROM catalog_requests WHERE id={ph}", (submit_req_id,)
    ).fetchone()
    if not verify_row or verify_row['status'] != 'pending':
        print(f"[catalog_request_submit] 커밋 후 검증 실패: req_id={submit_req_id}, row={verify_row}")
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.catalog_submit_verify_failed')}), 500

    # 관리자에게 알림 (실패해도 이미 접수된 신청에는 영향 없음)
    try:
        admin_rows = conn.execute(
            f"SELECT id FROM branches WHERE code='관리자' UNION "
            f"SELECT DISTINCT branch_id FROM users WHERE role='admin'"
        ).fetchall() if not USE_SQLITE else conn.execute(
            "SELECT DISTINCT branch_id id FROM users WHERE role='admin'"
        ).fetchall()
        branch_name_row = conn.execute(
            f'SELECT name FROM branches WHERE id={ph}', (target_bid,)
        ).fetchone()
        branch_name = branch_name_row['name'] if branch_name_row else str(target_bid)
        for ar in admin_rows:
            try:
                conn.execute(
                    f'INSERT INTO notifications (branch_id, message) VALUES ({ph},{ph})',
                    (ar['id'], f'[카탈로그 신청] {branch_name} 지점에서 신청서가 접수되었습니다.')
                )
            except Exception:
                pass
        conn.commit()
    except Exception as _e:
        print(f"[catalog_request_submit] 관리자 알림 처리 실패(신청 자체는 정상 접수됨): {_e}")
    conn.close()
    return jsonify({'ok': True, 'msg': T('flash.request_submitted')})


# ── 카탈로그 신청: 내역 조회 (지점) ──────────────────────────────────────────

@app.route('/catalog/requests')
@login_required
def catalog_requests_branch():
    _ensure_catalog_table()
    bid  = session.get('branch_id')
    role = session.get('role')
    if not bid and role != 'admin':
        return redirect(url_for('catalog'))

    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    if role == 'admin':
        reqs = conn.execute(
            'SELECT r.*, b.name branch_name, b.code branch_code '
            'FROM catalog_requests r JOIN branches b ON b.id=r.branch_id '
            "WHERE r.status != 'draft' ORDER BY r.updated_at DESC"
        ).fetchall()
    else:
        reqs = conn.execute(
            f'SELECT r.*, b.name branch_name, b.code branch_code '
            f'FROM catalog_requests r JOIN branches b ON b.id=r.branch_id '
            f"WHERE r.branch_id={ph} AND r.status!='draft' ORDER BY r.updated_at DESC",
            (bid,)
        ).fetchall()
    conn.close()
    return render_template('catalog_requests_list.html', requests=reqs)


# ── 카탈로그 신청: 상세 조회 ──────────────────────────────────────────────────

@app.route('/catalog/requests/<int:req_id>')
@login_required
def catalog_request_detail(req_id):
    T = _get_T()
    _ensure_catalog_table()
    bid  = session.get('branch_id')
    role = session.get('role')
    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    req  = conn.execute(
        f'SELECT r.*, b.name branch_name, b.code branch_code '
        f'FROM catalog_requests r JOIN branches b ON b.id=r.branch_id '
        f'WHERE r.id={ph}', (req_id,)
    ).fetchone()
    if not req:
        conn.close()
        flash(T('flash.application_not_found'), 'danger')
        return redirect(url_for('catalog_requests_branch'))
    if role != 'admin' and req['branch_id'] != bid:
        conn.close()
        flash(T('flash.no_permission'), 'danger')
        return redirect(url_for('catalog_requests_branch'))

    items = conn.execute(
        f'SELECT ri.*, COALESCE(cd.name, ri.item_name) item_name, '
        f'COALESCE(cd.cat, ri.item_cat) cat, cd.img, crif.custom_fields_answer '
        f'FROM catalog_request_items ri '
        f'LEFT JOIN catalog_defs cd ON cd.code=ri.item_code '
        f'LEFT JOIN catalog_request_item_fields crif ON crif.request_item_id=ri.id '
        f'WHERE ri.request_id={ph}', (req_id,)
    ).fetchall()
    conn.close()
    return render_template('catalog_request_detail.html',
        req=dict(req), items=_attach_custom_answers([dict(i) for i in items]))


# ── 카탈로그 신청: 관리자 액션 (승인/반려/대기) ───────────────────────────────

@app.route('/catalog/requests/<int:req_id>/action', methods=['POST'])
@login_required
def catalog_request_action(req_id):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'msg': T('flash.no_permission')}), 403
    _ensure_catalog_table()
    data   = request.get_json(silent=True) or {}
    action = data.get('action', '')           # approved | rejected | on_hold | pending
    reason = (data.get('reason') or '').strip()

    if action not in ('approved', 'rejected', 'on_hold', 'pending'):
        return jsonify({'ok': False, 'msg': T('flash.invalid_action')}), 400
    if action == 'rejected' and not reason:
        return jsonify({'ok': False, 'msg': T('flash.reject_reason_required')}), 400

    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    req  = conn.execute(
        f'SELECT r.*, b.name AS branch_name, b.email AS branch_email '
        f'FROM catalog_requests r JOIN branches b ON b.id=r.branch_id '
        f'WHERE r.id={ph}', (req_id,)
    ).fetchone()
    if not req:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.application_not_found')}), 404

    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"
    conn.execute(
        f"UPDATE catalog_requests SET status={ph}, reject_reason={ph}, updated_at={now_sql} WHERE id={ph}",
        (action, reason if action == 'rejected' else '', req_id)
    )
    # 전체 승인/반려 시 아이템 상태 동기화
    if action in ('approved', 'rejected'):
        conn.execute(
            f"UPDATE catalog_request_items SET item_status={ph}, item_reject_reason={ph} WHERE request_id={ph}",
            (action, reason if action == 'rejected' else '', req_id)
        )

    # 지점에 알림
    status_kr = {'approved':'승인','rejected':'반려','on_hold':'보류','pending':'검토중'}
    msg = f'[카탈로그 신청] 신청서가 {status_kr.get(action, action)} 처리되었습니다.'
    if action == 'rejected' and reason:
        msg += f' 사유: {reason}'
    try:
        conn.execute(
            f'INSERT INTO notifications (branch_id, message) VALUES ({ph},{ph})',
            (req['branch_id'], msg)
        )
    except Exception:
        pass
    conn.commit()

    # ── 승인/반려 시 이메일 발송 (부분승인과 동일한 방식) ──────────────
    if action in ('approved', 'rejected'):
        branch_email = (req['branch_email'] or '').strip()
        if branch_email:
            items = conn.execute(
                f"SELECT ri.quantity, COALESCE(cd.name, ri.item_name) AS item_name "
                f"FROM catalog_request_items ri "
                f"LEFT JOIN catalog_defs cd ON cd.code=ri.item_code "
                f"WHERE ri.request_id={ph}", (req_id,)
            ).fetchall()
            item_lines = '\n'.join(
                f"  - {it['item_name']} / {it['quantity']}개" for it in items
            )
            subj_map = {'approved': '승인', 'rejected': '반려'}
            mail_subject = f"[이스타항공] 운송아이템 신청 #{req_id} {subj_map[action]} 안내"
            if action == 'approved':
                mail_body = (
                    f"{req['branch_name']} 지점의 운송아이템 신청 #{req_id}이 승인되었습니다.\n\n"
                    f"[신청 항목]\n{item_lines}\n\n"
                    f"ZEGO에 로그인하여 신청 내역에서 확인해 주세요."
                )
            else:
                mail_body = (
                    f"{req['branch_name']} 지점의 운송아이템 신청 #{req_id}이 반려되었습니다.\n\n"
                    f"반려 사유: {reason}\n\n"
                    f"[신청 항목]\n{item_lines}\n\n"
                    f"ZEGO에 로그인하여 신청 내역에서 확인해 주세요."
                )
            mail_ok = send_mail([branch_email], mail_subject, mail_body)
            if not mail_ok:
                app.logger.warning(f'[카탈로그 승인/반려] 메일 발송 실패: req_id={req_id}, to={branch_email}')
    # ─────────────────────────────────────────────────────────────────

    conn.close()
    return jsonify({'ok': True, 'status': action})


@app.route('/catalog/requests/<int:req_id>/partial', methods=['POST'])
@login_required
def catalog_request_partial_action(req_id):
    """관리자 — 카탈로그 신청 항목별 부분 승인/반려"""
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'msg': T('flash.no_permission')}), 403

    data = request.get_json()
    if not data:
        return jsonify({'ok': False, 'msg': T('flash.invalid_request')}), 400

    items_data     = data.get('items', [])
    approve_reason = data.get('approve_reason', '').strip()
    if not items_data:
        return jsonify({'ok': False, 'msg': _get_T()('srv.no_items')}), 400

    conn    = get_db()
    ph      = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    req = conn.execute(
        f'SELECT r.*, b.name AS branch_name, b.email AS branch_email '
        f'FROM catalog_requests r JOIN branches b ON b.id=r.branch_id '
        f'WHERE r.id={ph}', (req_id,)
    ).fetchone()
    if not req:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.application_not_found')}), 404
    if req['status'] not in ('pending', 'partial'):
        conn.close()
        return jsonify({'ok': False, 'msg': _get_T()('srv.already_processed')}), 400

    for it in items_data:
        iid     = it.get('id')
        istatus = it.get('status', 'approved')
        ireason = it.get('reason', '').strip()
        if istatus not in ('approved', 'rejected') or not iid:
            continue
        conn.execute(
            f"UPDATE catalog_request_items "
            f"SET item_status={ph}, item_reject_reason={ph} "
            f"WHERE id={ph} AND request_id={ph}",
            (istatus, ireason, iid, req_id)
        )

    all_statuses = [r['item_status'] for r in conn.execute(
        f'SELECT item_status FROM catalog_request_items WHERE request_id={ph}', (req_id,)
    ).fetchall()]

    if all(s == 'approved' for s in all_statuses):
        new_status = 'approved'
    elif all(s == 'rejected' for s in all_statuses):
        new_status = 'rejected'
    elif any(s in ('approved', 'rejected') for s in all_statuses):
        new_status = 'partial'
    else:
        new_status = 'pending'

    conn.execute(
        f"UPDATE catalog_requests SET status={ph}, reject_reason={ph}, updated_at={now_sql} WHERE id={ph}",
        (new_status, approve_reason, req_id)
    )

    approved_cnt = all_statuses.count('approved')
    rejected_cnt = all_statuses.count('rejected')
    if new_status == 'partial':
        notif = (f'[운송아이템 부분승인] 신청 #{req_id} — '
                 f'승인 {approved_cnt}종 / 반려 {rejected_cnt}종')
    elif new_status == 'approved':
        notif = f'[운송아이템 신청 승인] 신청 #{req_id}가 승인되었습니다.'
    else:
        notif = f'[운송아이템 신청 반려] 신청 #{req_id}가 반려되었습니다.'
    if approve_reason:
        notif += f' 전달사항: {approve_reason}'
    try:
        conn.execute(
            f'INSERT INTO notifications (branch_id, message) VALUES ({ph},{ph})',
            (req['branch_id'], notif)
        )
    except Exception:
        pass
    conn.commit()

    branch_email = (req.get('branch_email') or '').strip()
    if branch_email:
        approved_items = conn.execute(
            f"SELECT ri.quantity, COALESCE(cd.name, ri.item_name) AS item_name "
            f"FROM catalog_request_items ri "
            f"LEFT JOIN catalog_defs cd ON cd.code=ri.item_code "
            f"WHERE ri.request_id={ph} AND ri.item_status='approved'",
            (req_id,)
        ).fetchall()
        rejected_items = conn.execute(
            f"SELECT ri.quantity, ri.item_reject_reason, COALESCE(cd.name, ri.item_name) AS item_name "
            f"FROM catalog_request_items ri "
            f"LEFT JOIN catalog_defs cd ON cd.code=ri.item_code "
            f"WHERE ri.request_id={ph} AND ri.item_status='rejected'",
            (req_id,)
        ).fetchall()
        subj_map = {'approved': '승인', 'rejected': '반려', 'partial': '부분승인'}
        mail_subject = f"[이스타항공] 운송아이템 신청 #{req_id} {subj_map[new_status]} 안내"
        lines = [f"{req['branch_name']} 지점 운송아이템 신청 #{req_id} 처리 결과입니다.\n"]
        if approve_reason:
            lines.append(f"전달사항: {approve_reason}\n")
        if approved_items:
            lines.append("[✔ 승인 항목]")
            for it in approved_items:
                lines.append(f"  {it['item_name']} / {it['quantity']}개")
            lines.append("")
        if rejected_items:
            lines.append("[✘ 반려 항목]")
            for it in rejected_items:
                rsn = f" — {it['item_reject_reason']}" if it['item_reject_reason'] else ''
                lines.append(f"  {it['item_name']} / {it['quantity']}개{rsn}")
            lines.append("")
        lines.append("ZEGO에 로그인하여 신청 내역에서 확인해 주세요.")
        mail_ok = send_mail([branch_email], mail_subject, '\n'.join(lines))
        if not mail_ok:
            app.logger.warning(f'[카탈로그 부분승인] 메일 발송 실패: req_id={req_id}, to={branch_email}')

    log_action('카탈로그_부분승인', f'#{req_id} → {new_status}')
    conn.close()
    return jsonify({'ok': True, 'status': new_status})


@app.route('/catalog/save', methods=['POST'])
@login_required
def catalog_save():
    T = _get_T()
    data     = request.get_json(silent=True) or {}
    bid      = session.get('branch_id')
    role     = session.get('role')
    # JSON의 null/NaN은 Python None → or 연산으로 세션 branch_id fallback
    _raw     = data.get('branch_id')
    target   = int(_raw) if _raw is not None else bid

    if role != 'admin' and target != bid:
        return jsonify({'ok': False, 'msg': T('flash.no_permission')}), 403
    if not target:
        return jsonify({'ok': False, 'msg': T('flash.no_branch_assigned')}), 400

    items = data.get('items', {})   # {item_code: quantity}

    conn  = get_db()
    for code, qty in items.items():
        qty = max(0, int(qty))
        if qty == 0:
            conn.execute(
                'DELETE FROM catalog_branch_items WHERE branch_id=%s AND item_code=%s',
                (target, code)
            )
        else:
            conn.execute('''
                INSERT INTO catalog_branch_items (branch_id, item_code, quantity, updated_at)
                VALUES (%s, %s, %s, NOW())
                ON CONFLICT (branch_id, item_code)
                DO UPDATE SET quantity=%s, updated_at=NOW()
            ''', (target, code, qty, qty))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/catalog/inventory')
@login_required
def catalog_inventory():
    _ensure_catalog_table()
    conn = get_db()
    bid  = session.get('branch_id')
    role = session.get('role')

    if role == 'admin':
        rows = conn.execute('''
            SELECT b.id, b.code, b.name, b.type,
                   cbi.item_code, cbi.quantity
            FROM branches b
            LEFT JOIN catalog_branch_items cbi ON b.id = cbi.branch_id
            ORDER BY b.type, b.code, cbi.item_code
        ''').fetchall()
    else:
        rows = conn.execute('''
            SELECT b.id, b.code, b.name, b.type,
                   cbi.item_code, cbi.quantity
            FROM branches b
            LEFT JOIN catalog_branch_items cbi ON b.id = cbi.branch_id
            WHERE b.id=%s
            ORDER BY cbi.item_code
        ''', (bid,)).fetchall()

    from collections import defaultdict
    branch_map  = {}
    branch_order = []
    for r in rows:
        bc = r['code']
        if bc not in branch_map:
            branch_map[bc] = {'name': r['name'], 'type': r['type'], 'items': {}}
            branch_order.append(bc)
        if r['item_code']:
            branch_map[bc]['items'][r['item_code']] = r['quantity']

    catalog_items = _get_catalog_items(conn)
    conn.close()

    _CATALOG_ORDER = [
        'GMP','CJU','CJJ','PUS','ICN',
        'NRT','KIX','FUK','CTS','OKA','KMJ','TKS',
        'BKK','CNX','DAD','CXR','PQC','MDC',
        'TSA','TPE','PVG','YNJ','CGO','YNT','HKG','ALA',
    ]
    _exclude = {'광명역', '서울역', '이지드랍', 'CARGO'}
    branch_order = [bc for bc in branch_order if bc not in _exclude]
    branch_order.sort(key=lambda bc: _CATALOG_ORDER.index(bc) if bc in _CATALOG_ORDER else 999)

    return render_template('catalog_inventory.html',
        catalog_items=catalog_items,
        branch_map=branch_map,
        branch_order=branch_order,
    )


@app.route('/catalog/inventory/export')
@login_required
def catalog_inventory_export():
    """지점별 운송아이템 보유현황 엑셀 다운로드"""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from datetime import date

    _ensure_catalog_table()
    conn = get_db()
    bid  = session.get('branch_id')
    role = session.get('role')

    if role == 'admin':
        rows = conn.execute('''
            SELECT b.id, b.code, b.name, b.type,
                   cbi.item_code, cbi.quantity
            FROM branches b
            LEFT JOIN catalog_branch_items cbi ON b.id = cbi.branch_id
            ORDER BY b.type, b.code, cbi.item_code
        ''').fetchall()
    else:
        rows = conn.execute('''
            SELECT b.id, b.code, b.name, b.type,
                   cbi.item_code, cbi.quantity
            FROM branches b
            LEFT JOIN catalog_branch_items cbi ON b.id = cbi.branch_id
            WHERE b.id=%s
            ORDER BY cbi.item_code
        ''', (bid,)).fetchall()

    branch_map  = {}
    branch_order = []
    for r in rows:
        bc = r['code']
        if bc not in branch_map:
            branch_map[bc] = {'name': r['name'], 'type': r['type'], 'items': {}}
            branch_order.append(bc)
        if r['item_code']:
            branch_map[bc]['items'][r['item_code']] = r['quantity']

    catalog_items = _get_catalog_items(conn)
    conn.close()

    _CATALOG_ORDER = [
        'GMP','CJU','CJJ','PUS','ICN',
        'NRT','KIX','FUK','CTS','OKA','KMJ','TKS',
        'BKK','CNX','DAD','CXR','PQC','MDC',
        'TSA','TPE','PVG','YNJ','CGO','YNT','HKG','ALA',
    ]
    _exclude = {'광명역', '서울역', '이지드랍', 'CARGO'}
    branch_order = [bc for bc in branch_order if bc not in _exclude]
    branch_order.sort(key=lambda bc: _CATALOG_ORDER.index(bc) if bc in _CATALOG_ORDER else 999)

    def _fill(hex_color):
        return PatternFill('solid', fgColor=hex_color.lstrip('#'))

    def _font(bold=False, color='000000', size=9):
        return Font(bold=bold, color=color, size=size)

    def _center():
        return Alignment(horizontal='center', vertical='center', wrap_text=True)

    def _left():
        return Alignment(horizontal='left', vertical='center', wrap_text=True)

    thin = Side(style='thin', color='D1D5DB')
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

    RED   = 'CC1625'; WHITE = 'FFFFFF'
    GRAY  = 'F8FAFC'; GRAY2 = '334155'
    OWNED_BG = 'F0FDF4'; OWNED_FG = '16A34A'
    TOTAL_BG = 'FFF7ED'; TOTAL_FG = 'C2410C'

    wb = Workbook()
    ws = wb.active
    ws.title = '지점별 보유현황'

    branch_cnt = len(branch_order)
    total_cols = 2 + branch_cnt + 1  # 분류 + 아이템명 + 지점들 + 보유지점수

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 30
    for col_idx in range(3, 2 + branch_cnt):
        ws.column_dimensions[get_column_letter(col_idx)].width = 7
    ws.column_dimensions[get_column_letter(2 + branch_cnt + 1)].width = 10

    # ── 행 1: 지점 코드 헤더 ──
    ws.row_dimensions[1].height = 20
    for col_idx, header in ((1, '분류'), (2, '아이템')):
        c = ws.cell(1, col_idx, header)
        c.fill = _fill(RED); c.font = _font(True, WHITE, 9)
        c.alignment = _center(); c.border = border_thin

    col = 3
    for bc in branch_order:
        c = ws.cell(1, col, bc)
        c.fill = _fill(RED); c.font = _font(True, WHITE, 9)
        c.alignment = _center(); c.border = border_thin
        col += 1
    c = ws.cell(1, col, '보유지점수')
    c.fill = _fill(GRAY2); c.font = _font(True, WHITE, 9)
    c.alignment = _center(); c.border = border_thin

    # ── 행 2: 지점명 ──
    ws.row_dimensions[2].height = 26
    ws.cell(2, 1, '').border = border_thin
    ws.cell(2, 2, '').border = border_thin
    col = 3
    for bc in branch_order:
        c = ws.cell(2, col, branch_map[bc]['name'])
        c.fill = _fill(GRAY); c.font = _font(False, '555555', 7)
        c.alignment = _center(); c.border = border_thin
        col += 1
    c = ws.cell(2, col, '')
    c.fill = _fill(GRAY); c.border = border_thin

    # ── 데이터 행 ──
    r = 3
    for item in catalog_items:
        owned_count = 0
        c = ws.cell(r, 1, item['cat'])
        c.font = _font(True, 'CC1625', 8); c.alignment = _left(); c.border = border_thin
        c = ws.cell(r, 2, item['name'])
        c.font = _font(False, '374151', 9); c.alignment = _left(); c.border = border_thin

        col = 3
        for bc in branch_order:
            qty = branch_map[bc]['items'].get(item['code'])
            c = ws.cell(r, col, qty if qty else '')
            if qty:
                owned_count += 1
                c.fill = _fill(OWNED_BG); c.font = _font(True, OWNED_FG, 9)
            else:
                c.font = _font(False, 'CCCCCC', 9)
            c.alignment = _center(); c.border = border_thin
            col += 1

        c = ws.cell(r, col, owned_count)
        c.fill = _fill(TOTAL_BG); c.font = _font(True, TOTAL_FG, 9)
        c.alignment = _center(); c.border = border_thin
        r += 1

    # ── 마지막 행: 지점별 총 보유 아이템 수 ──
    ws.row_dimensions[r].height = 18
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    c = ws.cell(r, 1, '지점별 총 보유 아이템 수')
    c.fill = _fill(GRAY); c.font = _font(True, '555555', 8)
    c.alignment = Alignment(horizontal='right', vertical='center')
    c.border = border_thin

    col = 3
    for bc in branch_order:
        bc_count = sum(1 for item in catalog_items if item['code'] in branch_map[bc]['items'])
        c = ws.cell(r, col, bc_count if bc_count else '')
        c.fill = _fill(GRAY); c.font = _font(True, RED, 9)
        c.alignment = _center(); c.border = border_thin
        col += 1
    c = ws.cell(r, col, '')
    c.fill = _fill(GRAY); c.border = border_thin

    ws.freeze_panes = 'C3'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    fname = f'지점별운송아이템보유현황_{date.today().strftime("%Y%m%d")}.xlsx'
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=fname
    )


# ── 관리자 카탈로그 편집 ───────────────────────────────────────────────────────

_STATIC_IMG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static', 'item_images')
_TMP_IMG_DIR    = '/tmp/item_images'


@app.route('/ci/<filename>')
def catalog_img(filename):
    """카탈로그 이미지 서빙: /tmp → static → DB(base64) 순 탐색.
    DB에서 읽은 이미지는 /tmp에 캐시해 다음 요청부터 DB 조회를 건너뜀."""
    import re as _re, base64 as _b64
    if not _re.match(r'^[\w\-]+\.(?:png|jpg|jpeg|webp)$', filename, _re.IGNORECASE):
        return '', 404

    _CC = 'public, max-age=86400, stale-while-revalidate=604800'

    # 1) /tmp 확인
    tmp_path = os.path.join(_TMP_IMG_DIR, filename)
    if os.path.isfile(tmp_path):
        resp = send_file(tmp_path)
        resp.headers['Cache-Control'] = _CC
        return resp
    # 2) static 확인
    static_path = os.path.join(_STATIC_IMG_DIR, filename)
    if os.path.isfile(static_path):
        from flask import send_from_directory
        resp = send_from_directory(_STATIC_IMG_DIR, filename)
        resp.headers['Cache-Control'] = _CC
        return resp
    # 3) DB img_data (base64) 폴백 — Vercel cold start 후에도 서빙 가능
    try:
        stem = os.path.splitext(filename)[0]
        conn = get_db()
        _ph  = '?' if USE_SQLITE else '%s'
        row  = conn.execute(
            f'SELECT img_data FROM catalog_defs WHERE img={_ph}', (stem,)
        ).fetchone()
        conn.close()
        if row and row['img_data']:
            img_bytes = _b64.b64decode(row['img_data'])
            # warm 인스턴스 내 /tmp 캐시 — 다음 요청부터 DB 조회 생략
            try:
                os.makedirs(_TMP_IMG_DIR, exist_ok=True)
                with open(tmp_path, 'wb') as _f:
                    _f.write(img_bytes)
            except Exception:
                pass
            resp = send_file(BytesIO(img_bytes), mimetype='image/png')
            resp.headers['Cache-Control'] = _CC
            return resp
    except Exception:
        pass
    # 4) Vercel CDN static 리다이렉트 (Lambda 파일시스템 접근 불가 환경)
    from flask import redirect as _redirect
    resp = _redirect('/static/item_images/' + filename, 301)
    resp.headers['Cache-Control'] = _CC
    return resp


@app.template_global()
def cat_img_url(img_stem):
    """카탈로그 이미지 URL — /ci/ 라우트 경유 (tmp 업로드 이미지 포함 모두 처리)"""
    return url_for('catalog_img', filename=img_stem + '.png')


@app.route('/admin/catalog/edit')
@login_required
def catalog_edit():
    """카탈로그 편집 페이지 제거 — 편집 기능은 /catalog 에서 직접 제공."""
    return redirect(url_for('catalog'))


@app.route('/admin/catalog/add', methods=['POST'])
@login_required
def catalog_add():
    T = _get_T()
    is_ajax = request.form.get('_ajax') == '1'
    def _fail(msg):
        if is_ajax:
            return jsonify({'ok': False, 'msg': msg})
        flash(msg, 'danger')
        return redirect(url_for('catalog'))

    if session.get('role') != 'admin':
        return _fail(T('flash.admin_required'))
    _ensure_catalog_table()

    name     = request.form.get('name', '').strip()
    cat      = request.form.get('cat', '').strip()
    sub_desc = request.form.get('sub_desc', '').strip()
    custom_code = request.form.get('code', '').strip()
    custom_fields = _parse_custom_fields(request.form.get('custom_fields', ''))

    if not name or not cat:
        return _fail(T('flash.name_cat_required'))

    f = request.files.get('image')
    if not f or not f.filename:
        return _fail(T('flash.select_image'))

    # 확장자는 원본 파일명에서 직접 추출 (secure_filename은 한글 등 비ASCII 제거로 확장자 오파싱 가능)
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in ('.png', '.jpg', '.jpeg', '.webp'):
        return _fail(T('flash.image_format_only'))

    import uuid
    uid       = uuid.uuid4().hex[:10]
    img_stem  = f'adm_{uid}'
    save_name = img_stem + '.png'

    # 저장 폴더: static/item_images가 쓰기 가능하면 우선, 아니면 /tmp/item_images (Vercel 등)
    if os.path.isdir(_STATIC_IMG_DIR) and os.access(_STATIC_IMG_DIR, os.W_OK):
        save_dir = _STATIC_IMG_DIR
    else:
        os.makedirs(_TMP_IMG_DIR, exist_ok=True)
        save_dir = _TMP_IMG_DIR

    save_path = os.path.join(save_dir, save_name)
    try:
        from PIL import Image as _PILImage
        _img = _PILImage.open(f.stream)
        _bg  = _PILImage.new('RGB', _img.size, (255, 255, 255))
        if _img.mode in ('RGBA', 'LA', 'P'):
            _img = _img.convert('RGBA')
            _bg.paste(_img, mask=_img.split()[3])
        else:
            _bg.paste(_img.convert('RGB'))
        _bg.save(save_path, 'PNG')
    except Exception:
        f.stream.seek(0)
        f.save(save_path)

    # 이미지를 base64로 DB에 저장 — Vercel cold start 후 /tmp가 날아가도 서빙 가능
    import base64 as _b64
    try:
        with open(save_path, 'rb') as _fh:
            img_data_b64 = _b64.b64encode(_fh.read()).decode()
    except Exception:
        img_data_b64 = ''

    code = custom_code if custom_code else f'adm_{uid}'
    # Validate code uniqueness
    conn = get_db()
    existing = conn.execute('SELECT code FROM catalog_defs WHERE code=%s', (code,)).fetchone()
    if existing:
        conn.close()
        return _fail(T('flash.code_in_use').format(code=code))

    max_sort = conn.execute(
        'SELECT COALESCE(MAX(sort_order), 0) AS m FROM catalog_defs WHERE cat=%s', (cat,)
    ).fetchone()['m']
    # 정렬순서: 입력값이 있으면 사용, 비우면 카테고리 내 마지막 + 10
    try:
        _sort_in = request.form.get('sort_order', '').strip()
        new_sort = int(_sort_in) if _sort_in else max_sort + 10
    except (ValueError, TypeError):
        new_sort = max_sort + 10

    try:
        conn.execute(
            'INSERT INTO catalog_defs (code, img, name, cat, sub_desc, sort_order, img_data) '
            'VALUES (%s, %s, %s, %s, %s, %s, %s)',
            (code, img_stem, name, cat, sub_desc, new_sort, img_data_b64)
        )
        conn.commit()
    except Exception as _e:
        conn.rollback()
        conn.close()
        app.logger.error(f'[catalog_add] {_e}')
        return _fail(f'저장 중 오류가 발생했습니다: {_e}')
    _set_item_custom_fields(conn, code, custom_fields)
    _set_item_req_options(conn, code, request.form.get('req_options'))
    _set_item_price(conn, code, request.form.get('unit_price'))
    conn.close()
    _invalidate_catalog_cache()
    if is_ajax:
        return jsonify({'ok': True, 'msg': T('flash.item_added').format(name=name)})
    flash(T('flash.item_added').format(name=name), 'success')
    return redirect(url_for('catalog'))


@app.route('/admin/catalog/update', methods=['POST'])
@login_required
def catalog_update():
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'msg': T('flash.no_permission')}), 403
    _ensure_catalog_table()

    code     = request.form.get('code', '').strip()
    new_code = request.form.get('new_code', '').strip() or code
    name     = request.form.get('name', '').strip()
    cat      = request.form.get('cat', '').strip()
    sub_desc = request.form.get('sub_desc', '').strip()
    custom_fields = _parse_custom_fields(request.form.get('custom_fields', ''))
    try:
        sort_order = int(request.form.get('sort_order', 0) or 0)
    except (ValueError, TypeError):
        sort_order = 0

    if not code or not new_code or not name or not cat:
        return jsonify({'ok': False, 'msg': T('flash.missing_required')}), 400

    conn = get_db()
    existing = conn.execute(
        'SELECT img, img_data, sort_order FROM catalog_defs WHERE code=%s', (code,)
    ).fetchone()
    if not existing:
        conn.close()
        return jsonify({'ok': False, 'msg': T('flash.item_not_found')}), 404

    # 코드 변경 시 중복 확인 + branch_items 연동
    if new_code != code:
        dup = conn.execute('SELECT code FROM catalog_defs WHERE code=%s', (new_code,)).fetchone()
        if dup:
            conn.close()
            return jsonify({'ok': False, 'msg': T('flash.code_in_use').format(code=new_code)})
        conn.execute(
            'UPDATE catalog_branch_items SET item_code=%s WHERE item_code=%s', (new_code, code)
        )
        conn.execute(
            'UPDATE catalog_item_fields SET item_code=%s WHERE item_code=%s', (new_code, code)
        )
        conn.execute(
            'UPDATE catalog_item_options SET item_code=%s WHERE item_code=%s', (new_code, code)
        )

    img_stem     = existing['img']
    img_data_b64 = existing['img_data'] or ''
    new_img_url  = None

    f = request.files.get('image')
    if f and f.filename:
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in ('.png', '.jpg', '.jpeg', '.webp'):
            conn.close()
            return jsonify({'ok': False, 'msg': T('flash.image_format_only')}), 400

        import uuid as _uuid
        uid       = _uuid.uuid4().hex[:10]
        img_stem  = f'adm_{uid}'
        save_name = img_stem + '.png'

        if os.path.isdir(_STATIC_IMG_DIR) and os.access(_STATIC_IMG_DIR, os.W_OK):
            save_dir = _STATIC_IMG_DIR
        else:
            os.makedirs(_TMP_IMG_DIR, exist_ok=True)
            save_dir = _TMP_IMG_DIR

        save_path = os.path.join(save_dir, save_name)
        try:
            from PIL import Image as _PILImage
            _img = _PILImage.open(f.stream)
            _bg  = _PILImage.new('RGB', _img.size, (255, 255, 255))
            if _img.mode in ('RGBA', 'LA', 'P'):
                _img = _img.convert('RGBA')
                _bg.paste(_img, mask=_img.split()[3])
            else:
                _bg.paste(_img.convert('RGB'))
            _bg.save(save_path, 'PNG')
        except Exception:
            f.stream.seek(0)
            f.save(save_path)

        import base64 as _b64
        try:
            with open(save_path, 'rb') as _fh:
                img_data_b64 = _b64.b64encode(_fh.read()).decode()
        except Exception:
            img_data_b64 = ''

        new_img_url = url_for('catalog_img', filename=img_stem + '.png')

    try:
        conn.execute(
            'UPDATE catalog_defs SET code=%s, name=%s, cat=%s, sub_desc=%s, '
            'img=%s, img_data=%s, sort_order=%s WHERE code=%s',
            (new_code, name, cat, sub_desc, img_stem, img_data_b64, sort_order, code)
        )
        conn.commit()
    except Exception as _e:
        conn.rollback()
        conn.close()
        app.logger.error(f'[catalog_update] {_e}')
        return jsonify({'ok': False, 'msg': _get_T()('srv.save_error').format(e=_e)}), 500
    _set_item_custom_fields(conn, new_code, custom_fields)
    _set_item_req_options(conn, new_code, request.form.get('req_options'))
    _set_item_price(conn, new_code, request.form.get('unit_price'))
    import json as _json
    req_opts = _json.dumps(_get_item_req_options(conn, new_code, cat))
    conn.close()
    _invalidate_catalog_cache()
    resp = {'ok': True, 'sub_desc': sub_desc, 'new_code': new_code, 'custom_fields': custom_fields,
            'req_options': req_opts}
    if new_img_url:
        resp['img_url'] = new_img_url
    return jsonify(resp)


@app.route('/admin/catalog/delete', methods=['POST'])
@login_required
def catalog_delete():
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'msg': T('flash.no_permission')}), 403
    _ensure_catalog_table()
    code = request.get_json(silent=True, force=True).get('code', '') if request.is_json else request.form.get('code', '')
    if not code:
        return jsonify({'ok': False, 'msg': T('flash.no_code')}), 400
    conn = get_db()
    conn.execute('UPDATE catalog_defs SET user_deleted=TRUE WHERE code=%s', (code,))
    conn.execute('DELETE FROM catalog_branch_items WHERE item_code=%s', (code,))
    conn.commit()
    conn.close()
    _invalidate_catalog_cache()
    return jsonify({'ok': True})


@app.route('/admin/users')
@login_required
def manage_users():
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_required'), 'danger')
        return redirect(url_for('dashboard'))
    conn = get_db()
    users    = conn.execute('''
        SELECT u.*, b.name branch_name, b.code branch_code
        FROM users u LEFT JOIN branches b ON u.branch_id = b.id
        ORDER BY u.role DESC, u.username
    ''').fetchall()
    branches = conn.execute('SELECT * FROM branches ORDER BY type, code').fetchall()
    conn.close()
    return render_template('users.html', users=users, branches=branches)


@app.route('/admin/users/create', methods=['POST'])
@login_required
def create_user():
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403

    username  = request.form.get('username', '').strip()
    branch_id = request.form.get('branch_id') or None
    role      = request.form.get('role', 'staff')

    if not username:
        flash(T('flash.id_pw_required'), 'danger')
        return redirect(url_for('manage_users'))

    conn = get_db()
    try:
        conn.execute(
            'INSERT INTO users (username, password, branch_id, role, password_changed_at) VALUES (%s,%s,%s,%s,NULL)',
            (username, hash_pw('$eastar12'), branch_id, role)
        )
        conn.commit()
        flash(T('flash.account_created').format(username=username), 'success')
    except (psycopg2.errors.UniqueViolation, sqlite3.IntegrityError):
        conn.rollback()
        flash(T('flash.username_exists').format(username=username), 'danger')
    finally:
        conn.close()
    return redirect(url_for('manage_users'))


@app.route('/admin/users/<int:uid>/delete', methods=['POST'])
@login_required
def delete_user(uid):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False}), 403
    if uid == session.get('user_id'):
        flash(T('flash.cannot_delete_self'), 'danger')
        return redirect(url_for('manage_users'))
    conn = get_db()
    conn.execute('DELETE FROM users WHERE id=%s', (uid,))
    conn.commit()
    conn.close()
    flash(T('flash.account_deleted'), 'success')
    return redirect(url_for('manage_users'))


@app.route('/admin/users/<int:uid>/reset-password', methods=['POST'])
@login_required
def reset_user_password(uid):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False}), 403
    conn = get_db()
    conn.execute('UPDATE users SET password=%s, password_changed_at=NULL WHERE id=%s', (hash_pw('$eastar12'), uid))
    conn.commit()
    conn.close()
    flash(T('flash.pw_reset'), 'success')
    return redirect(url_for('manage_users'))


# ── 지점 이메일 관리 ──────────────────────────────────────────────────────────

@app.route('/admin/branches/<int:bid>/update-email', methods=['POST'])
@login_required
def update_branch_email(bid):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403
    email = request.form.get('email', '').strip()
    conn = get_db()
    conn.execute('UPDATE branches SET email=%s WHERE id=%s', (email or None, bid))
    conn.commit()
    conn.close()
    flash(T('flash.email_saved'), 'success')
    return redirect(url_for('manage_users') + '#branch-emails')


@app.route('/admin/test-email')
@login_required
def test_email():
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403
    to = request.args.get('to', '').strip()
    if not to:
        return jsonify({'ok': False, 'error': T('flash.test_email_to_required')})
    if not MAIL_HOST:
        return jsonify({'ok': False, 'error': T('flash.mail_host_not_set')})
    try:
        msg = MIMEMultipart('alternative')
        msg['Subject'] = '[ZEGO] 이메일 발송 테스트'
        msg['From']    = MAIL_FROM
        msg['To']      = to
        msg.attach(MIMEText('ZEGO 이메일 발송 테스트입니다.', 'plain', 'utf-8'))
        with smtplib.SMTP(MAIL_HOST, MAIL_PORT, timeout=10) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(MAIL_USER, MAIL_PASS)
            server.sendmail(MAIL_FROM, [to], msg.as_string())
        return jsonify({'ok': True, 'message': T('flash.email_send_success').format(to=to)})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)})


# ── 비밀번호 변경 (본인) ───────────────────────────────────────────────────────

@app.route('/change-password', methods=['GET', 'POST'])
@login_required
def change_password():
    if request.method == 'POST':
        T = _get_T()
        cur_pw  = request.form.get('current_password', '').strip()
        new_pw  = request.form.get('new_password', '').strip()
        conf_pw = request.form.get('confirm_password', '').strip()

        conn = get_db()
        user = conn.execute('SELECT * FROM users WHERE id=%s', (session['user_id'],)).fetchone()

        if not verify_pw(cur_pw, user['password']):
            flash(T('flash.current_pw_wrong'), 'danger')
            conn.close()
            return redirect(url_for('change_password'))
        pw_err = validate_password(new_pw, _get_T(), old_pw=cur_pw)
        if pw_err:
            flash(pw_err, 'danger')
            conn.close()
            return redirect(url_for('change_password'))
        if new_pw != conf_pw:
            flash(T('flash.new_pw_mismatch'), 'danger')
            conn.close()
            return redirect(url_for('change_password'))

        conn.execute(
            'UPDATE users SET password=%s, password_changed_at=NOW() WHERE id=%s',
            (hash_pw(new_pw), session['user_id'])
        )
        conn.commit()
        conn.close()
        session['_pwd_changed_at'] = datetime.now(timezone.utc).timestamp()
        log_action('비밀번호변경')
        flash(T('flash.pw_changed'), 'success')
        return redirect(url_for('dashboard'))

    return render_template('change_password.html')


# ── 일괄 입고 처리 ─────────────────────────────────────────────────────────

@app.route('/api/bulk-inbound', methods=['POST'])
@login_required
def bulk_inbound():
    T = _get_T()
    data  = request.get_json(silent=True) or {}
    items = data.get('items', [])
    if not items:
        return jsonify({'ok': False, 'msg': T('flash.no_inbound_items')}), 400

    conn    = get_db()
    role    = session.get('role')
    my_bid  = session.get('branch_id')
    success = []
    failed  = []

    for item in items:
        try:
            bid  = int(item['branch_id'])
            fid  = int(item['form_type_id'])
            qty  = int(item['quantity'])
            note = item.get('notes', '')
            tx_date = item.get('transaction_date', datetime.now(timezone.utc).strftime('%Y-%m-%d'))

            if role != 'admin' and bid != my_bid:
                failed.append({'branch_id': bid, 'form_type_id': fid, 'reason': '권한 없음'})
                continue
            if qty <= 0:
                failed.append({'branch_id': bid, 'form_type_id': fid, 'reason': '수량 오류'})
                continue

            conn.execute('''
                INSERT INTO inventory (branch_id, form_type_id, quantity, last_updated)
                VALUES (%s,%s,%s,NOW())
                ON CONFLICT(branch_id, form_type_id) DO UPDATE SET
                  quantity     = inventory.quantity + EXCLUDED.quantity,
                  last_updated = NOW()
            ''', (bid, fid, qty))
            conn.execute(
                "INSERT INTO transactions "
                "(type, form_type_id, to_branch_id, quantity, notes, created_by, transaction_date) "
                "VALUES ('IN',%s,%s,%s,%s,%s,%s)",
                (fid, bid, qty, note, session['username'], tx_date)
            )
            # 입고 후에도 여전히 부족한 경우 알림
            inv_after = conn.execute(
                'SELECT i.quantity, i.min_threshold, f.name fn, b.name bn '
                'FROM inventory i JOIN form_types f ON i.form_type_id=f.id '
                'JOIN branches b ON i.branch_id=b.id '
                'WHERE i.branch_id=%s AND i.form_type_id=%s', (bid, fid)
            ).fetchone()
            if inv_after and inv_after['quantity'] <= inv_after['min_threshold']:
                dup = conn.execute(
                    "SELECT id FROM notifications WHERE branch_id=%s AND is_read=0 AND message LIKE %s LIMIT 1",
                    (bid, f'%{inv_after["fn"]}%')
                ).fetchone()
                if not dup:
                    sl = '소진' if inv_after['quantity'] == 0 else '부족'
                    conn.execute(
                        "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
                        (bid, f'[재고{sl}] {inv_after["bn"]} — {inv_after["fn"]} 잔여 {inv_after["quantity"]}개')
                    )
            success.append({'branch_id': bid, 'form_type_id': fid, 'quantity': qty})
        except Exception as e:
            failed.append({'branch_id': item.get('branch_id'), 'form_type_id': item.get('form_type_id'),
                           'reason': str(e)})

    if success:
        conn.commit()
    conn.close()
    return jsonify({'ok': True, 'processed': len(success), 'failed': failed})


# ── 보유 지점 상세 API ────────────────────────────────────────────────────────

@app.route('/api/inventory/branches')
@login_required
def api_inventory_branches():
    fid = request.args.get('form_type_id')
    bf  = request.args.get('branch_id', '')
    if not fid:
        return jsonify([])

    conn = get_db()
    conditions, params = ['i.form_type_id=%s'], [fid]

    if session.get('role') != 'admin' and session.get('branch_id'):
        conditions.append('i.branch_id=%s')
        params.append(session['branch_id'])
    elif bf:
        conditions.append('i.branch_id=%s')
        params.append(bf)

    rows = conn.execute(f'''
        SELECT b.code branch_code, b.name branch_name, b.type branch_type,
               i.quantity, i.last_updated, i.min_threshold, f.name form_name
        FROM inventory i
        JOIN branches b ON i.branch_id = b.id
        JOIN form_types f ON i.form_type_id = f.id
        WHERE {" AND ".join(conditions)}
        ORDER BY b.type, b.code
    ''', params).fetchall()
    conn.close()
    result = []
    for r in rows:
        d = dict(r)
        d['last_updated'] = dt_filter(d['last_updated'])
        result.append(d)
    return jsonify(result)


# ── 지점 이메일 맵 API ────────────────────────────────────────────────────────

@app.route('/api/branches/emails')
@login_required
def api_branch_emails():
    """전체 지점 이메일 맵 반환: {branch_id: email}"""
    conn = get_db()
    rows = conn.execute('SELECT id, email FROM branches').fetchall()
    conn.close()
    return jsonify({str(r['id']): (r['email'] or '') for r in rows})


# ── 지점 이메일 관리 (관리자) ─────────────────────────────────────────────────

@app.route('/admin/branches/emails', methods=['GET', 'POST'])
@login_required
def admin_branch_emails():
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_required'), 'danger')
        return redirect(url_for('dashboard'))
    conn = get_db()
    ph   = '%s' if not USE_SQLITE else '?'
    if request.method == 'POST':
        data = request.form.to_dict()
        for key, val in data.items():
            if key.startswith('email_'):
                bid = key[6:]  # 'email_123' → '123'
                email_val = val.strip()
                conn.execute(
                    f'UPDATE branches SET email={ph} WHERE id={ph}',
                    (email_val, bid)
                )
        conn.commit()
        conn.close()
        flash(T('flash.branch_email_saved'), 'success')
        return redirect(url_for('admin_branch_emails'))
    branches = conn.execute(
        'SELECT id, code, name, type, COALESCE(email, \'\') AS email FROM branches ORDER BY type, code'
    ).fetchall()
    conn.close()
    return render_template('branch_emails.html', branches=branches)


# ── 최소기준 수정 ─────────────────────────────────────────────────────────────

@app.route('/api/update_threshold', methods=['POST'])
@login_required
def update_threshold():
    T = _get_T()
    data = request.get_json()
    form_type_id = data.get('form_type_id')
    branch_id    = data.get('branch_id')
    threshold    = data.get('threshold')
    if form_type_id is None or threshold is None or int(threshold) < 0:
        return jsonify({'ok': False, 'error': T('flash.invalid_value')}), 400
    conn = get_db()
    if branch_id:
        conn.execute('UPDATE inventory SET min_threshold=%s WHERE branch_id=%s AND form_type_id=%s',
                     (int(threshold), branch_id, form_type_id))
    else:
        # branch_id 없으면 전체 지점 일괄 업데이트 (fallback)
        conn.execute('UPDATE inventory SET min_threshold=%s WHERE form_type_id=%s',
                     (int(threshold), form_type_id))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


# ── Excel 헬퍼 ────────────────────────────────────────────────────────────────

def _make_header_style():
    from openpyxl.styles import Font, PatternFill, Alignment
    fill   = PatternFill('solid', fgColor='1A2340')
    font   = Font(color='FFFFFF', bold=True, size=10)
    align  = Alignment(horizontal='center', vertical='center')
    return fill, font, align

def _border():
    from openpyxl.styles import Border, Side
    s = Side(style='thin', color='D0D7E3')
    return Border(left=s, right=s, top=s, bottom=s)

def _apply_header(ws, headers, col_widths):
    from openpyxl.utils import get_column_letter
    fill, font, align = _make_header_style()
    for col, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill, cell.font, cell.alignment = fill, font, align
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 22

def _cell_border(ws, row, col):
    ws.cell(row=row, column=col).border = _border()


# ── 재고현황 Excel 다운로드 ───────────────────────────────────────────────────

@app.route('/inventory/download')
@login_required
def inventory_download():
    conn = get_db()
    bf, ff = request.args.get('branch_id',''), request.args.get('form_type_id','')
    conditions, params = ['1=1'], []

    if session.get('role') != 'admin' and session.get('branch_id'):
        conditions.append('i.branch_id=%s'); params.append(session['branch_id'])
    elif bf:
        conditions.append('i.branch_id=%s'); params.append(bf)
    if ff:
        conditions.append('i.form_type_id=%s'); params.append(ff)

    rows = conn.execute(f'''
        SELECT i.*, f.name form_name, f.unit, f.unit_detail, f.unit_price, i.min_threshold,
               b.name branch_name, b.code branch_code, b.type branch_type
        FROM inventory i
        JOIN form_types f ON i.form_type_id = f.id
        JOIN branches b ON i.branch_id = b.id
        WHERE {" AND ".join(conditions)}
        ORDER BY b.type, b.code, f.name
    ''', params).fetchall()
    conn.close()

    is_admin = session.get('role') == 'admin'

    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '재고현황'

    if is_admin:
        headers    = ['구분','지점코드','지점명','양식명','단위','단위상세','현재수량','최소기준','상태','단가(원)','재고금액(원)','최종업데이트']
        col_widths = [8, 10, 14, 32, 8, 12, 10, 10, 8, 12, 14, 20]
    else:
        headers    = ['구분','지점코드','지점명','양식명','단위','단위상세','현재수량','최소기준','상태','최종업데이트']
        col_widths = [8, 10, 14, 32, 8, 12, 10, 10, 8, 20]
    _apply_header(ws, headers, col_widths)

    type_map = {'DOM':'국내','INTL':'국제','CARGO':'화물'}
    green  = PatternFill('solid', fgColor='D1FAE5')
    yellow = PatternFill('solid', fgColor='FEF9C3')
    red    = PatternFill('solid', fgColor='FEE2E2')

    for r, row in enumerate(rows, 2):
        qty = row['quantity']
        thr = row['min_threshold']
        status = '소진' if qty == 0 else ('부족' if qty <= thr else '정상')
        color  = red    if qty == 0 else (yellow if qty <= thr else green)
        if is_admin:
            vals = [
                type_map.get(row['branch_type'], row['branch_type']),
                row['branch_code'], row['branch_name'], row['form_name'],
                row['unit'], row['unit_detail'], qty, thr, status,
                row['unit_price'], qty * (row['unit_price'] or 0),
                str(row['last_updated'] or '')[:16],
            ]
        else:
            vals = [
                type_map.get(row['branch_type'], row['branch_type']),
                row['branch_code'], row['branch_name'], row['form_name'],
                row['unit'], row['unit_detail'], qty, thr, status,
                str(row['last_updated'] or '')[:16],
            ]
        status_col = 9
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border    = _border()
            cell.alignment = Alignment(vertical='center')
            if c in (7, 8):
                cell.alignment = Alignment(horizontal='center', vertical='center')
            if c == status_col:
                cell.fill = color
                cell.alignment = Alignment(horizontal='center', vertical='center')
            if is_admin and c in (10, 11):
                cell.alignment = Alignment(horizontal='right', vertical='center')
                cell.number_format = '#,##0'
        ws.row_dimensions[r].height = 16

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}1'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    from datetime import date
    fname = f'재고현황_{date.today().strftime("%Y%m%d")}.xlsx'
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ── 입출고이력 Excel 다운로드 ─────────────────────────────────────────────────

@app.route('/transactions/download')
@login_required
def transactions_download():
    conn = get_db()
    bf        = request.args.get('branch_id', '')
    ff        = request.args.get('form_type_id', '')
    tf        = request.args.get('type', '')
    month_f   = request.args.get('month_f', '')
    date_from = request.args.get('date_from', '')
    date_to   = request.args.get('date_to', '')

    conditions, params = ['1=1'], []
    role, bid = session.get('role'), session.get('branch_id')

    if role != 'admin' and bid:
        conditions.append('(t.from_branch_id=%s OR t.to_branch_id=%s)'); params.extend([bid, bid])
    elif bf:
        conditions.append('(t.from_branch_id=%s OR t.to_branch_id=%s)'); params.extend([bf, bf])
    if ff:
        conditions.append('t.form_type_id=%s'); params.append(ff)
    if tf:
        conditions.append('t.type=%s'); params.append(tf)
    if month_f:
        conditions.append("TO_CHAR(t.transaction_date, 'YYYY-MM') = %s"); params.append(month_f)
    if date_from:
        conditions.append('t.transaction_date >= %s'); params.append(date_from)
    if date_to:
        conditions.append('t.transaction_date <= %s'); params.append(date_to)

    rows = conn.execute(f'''
        SELECT t.*, f.name form_name, f.unit,
               fb.name from_branch_name, fb.code from_branch_code,
               tb.name to_branch_name,   tb.code to_branch_code
        FROM transactions t
        JOIN form_types f ON t.form_type_id = f.id
        LEFT JOIN branches fb ON t.from_branch_id = fb.id
        LEFT JOIN branches tb ON t.to_branch_id   = tb.id
        WHERE {" AND ".join(conditions)}
        ORDER BY t.transaction_date DESC, t.created_at DESC
    ''', params).fetchall()
    conn.close()

    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '입출고이력'

    headers    = ['거래일자','등록일시','구분','양식명','단위','출발지점코드','출발지점','도착지점코드','도착지점','수량','비고','처리자']
    col_widths = [12, 16, 8, 32, 8, 12, 14, 12, 14, 10, 20, 12]
    _apply_header(ws, headers, col_widths)

    type_kr = {'IN':'입고', 'OUT':'출고', 'TRANSFER':'이전'}
    in_fill  = PatternFill('solid', fgColor='D1FAE5')
    out_fill = PatternFill('solid', fgColor='FEE2E2')
    tr_fill  = PatternFill('solid', fgColor='DBEAFE')

    for r, row in enumerate(rows, 2):
        t_kr = type_kr.get(row['type'], row['type'])
        fill = in_fill if row['type']=='IN' else (out_fill if row['type']=='OUT' else tr_fill)
        vals = [
            str(row['transaction_date'] or '')[:10],
            str(row['created_at'] or '')[:16], t_kr, row['form_name'], row['unit'],
            row['from_branch_code'] or '', row['from_branch_name'] or '',
            row['to_branch_code']   or '', row['to_branch_name']   or '',
            row['quantity'], row['notes'] or '', row['created_by'] or '',
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border    = _border()
            cell.alignment = Alignment(vertical='center')
            if c == 3:
                cell.fill = fill
                cell.alignment = Alignment(horizontal='center', vertical='center')
            if c == 10:
                cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[r].height = 16

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}1'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    from datetime import date
    fname = f'입출고이력_{date.today().strftime("%Y%m%d")}.xlsx'
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


with app.app_context():
    try:
        init_db()
    except Exception as _e:
        print(f"[init_db] {_e}")


# ── 5년 경과 데이터 자동 파기 (관리자 전용) ──────────────────────────────────

@app.route('/bulk-outbound')
@login_required
def bulk_outbound_page():
    # 출고 페이지의 '일괄 출고' 탭으로 통합됨
    return redirect(url_for('outbound', tab='bulk', branch_id=request.args.get('branch_id', '')))


@app.route('/transfer/my-requests')
@login_required
def my_transfer_requests():
    conn = get_db()
    role = session.get('role')
    bid  = session.get('branch_id')
    status_f   = request.args.get('status', '')
    date_from  = request.args.get('date_from', '')
    date_to    = request.args.get('date_to', '')
    page       = max(1, int(request.args.get('page', 1)))
    per_page   = 20

    conditions = ['1=1']
    params     = []
    if role != 'admin' and bid:
        conditions.append('(tr.from_branch_id=%s OR tr.to_branch_id=%s)')
        params.extend([bid, bid])
    if status_f:
        conditions.append('tr.status=%s'); params.append(status_f)
    if date_from:
        conditions.append('tr.created_at >= %s'); params.append(date_from)
    if date_to:
        conditions.append('tr.created_at <= %s'); params.append(date_to + ' 23:59:59')

    total = conn.execute(
        f'SELECT COUNT(*) AS cnt FROM transfer_requests tr WHERE {" AND ".join(conditions)}',
        params
    ).fetchone()['cnt']

    rows = conn.execute(
        _TR_SELECT + f' WHERE {" AND ".join(conditions)} ORDER BY tr.created_at DESC LIMIT {per_page} OFFSET {(page-1)*per_page}',
        params
    ).fetchall()
    conn.close()

    total_pages = max(1, (total + per_page - 1) // per_page)
    return render_template('my_transfers.html', rows=rows,
                           status_f=status_f, date_from=date_from, date_to=date_to,
                           page=page, total_pages=total_pages, total=total)


@app.route('/admin/access-logs')
@login_required
def access_logs_view():
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_required'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()
    username_f = request.args.get('username', '')
    action_f   = request.args.get('action', '')
    date_from  = request.args.get('date_from', '')
    date_to    = request.args.get('date_to', '')
    page       = max(1, int(request.args.get('page', 1)))
    per_page   = 50

    conditions, params = ['1=1'], []
    if username_f:
        conditions.append('username LIKE %s'); params.append(f'%{username_f}%')
    if action_f:
        conditions.append('action LIKE %s'); params.append(f'%{action_f}%')
    if date_from:
        conditions.append('created_at >= %s'); params.append(date_from)
    if date_to:
        conditions.append('created_at <= %s'); params.append(date_to + ' 23:59:59')

    total = conn.execute(
        f'SELECT COUNT(*) AS cnt FROM access_logs WHERE {" AND ".join(conditions)}', params
    ).fetchone()['cnt']
    logs = conn.execute(
        f'SELECT * FROM access_logs WHERE {" AND ".join(conditions)} '
        f'ORDER BY created_at DESC LIMIT {per_page} OFFSET {(page-1)*per_page}',
        params
    ).fetchall()
    conn.close()

    total_pages = max(1, (total + per_page - 1) // per_page)
    return render_template('access_logs.html', logs=logs,
                           username_f=username_f, action_f=action_f,
                           date_from=date_from, date_to=date_to,
                           page=page, total_pages=total_pages, total=total)


@app.route('/api/notifications/read-all', methods=['POST'])
@login_required
def notifications_read_all():
    bid = session.get('branch_id')
    if not bid and session.get('role') != 'admin':
        return jsonify({'ok': False}), 403
    conn = get_db()
    if session.get('role') == 'admin':
        conn.execute('UPDATE notifications SET is_read=1 WHERE is_read=0')
    else:
        conn.execute('UPDATE notifications SET is_read=1 WHERE branch_id=%s AND is_read=0', (bid,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/notifications/history')
@login_required
def notification_history():
    conn = get_db()
    role = session.get('role')
    bid  = session.get('branch_id')
    page     = max(1, int(request.args.get('page', 1)))
    per_page = 30
    branch_f = request.args.get('branch_id', '') if role == 'admin' else ''
    branches = []

    if role == 'admin':
        conditions, params = ['1=1'], []
        if branch_f:
            conditions.append('n.branch_id=%s'); params.append(branch_f)
        where = ' AND '.join(conditions)
        total = conn.execute(
            f'SELECT COUNT(*) AS cnt FROM notifications n WHERE {where}', params
        ).fetchone()['cnt']
        rows = conn.execute(
            f'SELECT n.id, n.message, n.is_read, n.created_at, b.name AS branch_name '
            f'FROM notifications n JOIN branches b ON b.id = n.branch_id '
            f'WHERE {where} '
            f'ORDER BY n.id DESC LIMIT {per_page} OFFSET {(page-1)*per_page}',
            params
        ).fetchall()
        branches = conn.execute('SELECT id, name FROM branches ORDER BY type, code').fetchall()
    elif bid:
        total = conn.execute(
            'SELECT COUNT(*) AS cnt FROM notifications WHERE branch_id=%s', (bid,)
        ).fetchone()['cnt']
        rows = conn.execute(
            f'SELECT id, message, is_read, created_at FROM notifications '
            f'WHERE branch_id=%s ORDER BY id DESC LIMIT {per_page} OFFSET {(page-1)*per_page}',
            (bid,)
        ).fetchall()
    else:
        total, rows = 0, []
    conn.close()

    total_pages = max(1, (total + per_page - 1) // per_page)
    return render_template('notification_history.html', rows=rows, page=page,
                           total_pages=total_pages, total=total, role=role,
                           branches=branches, branch_f=branch_f)


@app.route('/api/bulk-outbound', methods=['POST'])
@login_required
def bulk_outbound():
    T = _get_T()
    data  = request.get_json(silent=True) or {}
    items = data.get('items', [])
    if not items:
        return jsonify({'ok': False, 'msg': T('flash.no_outbound_items')}), 400

    conn    = get_db()
    role    = session.get('role')
    my_bid  = session.get('branch_id')
    success = []
    failed  = []

    for item in items:
        try:
            bid  = int(item['branch_id'])
            fid  = int(item['form_type_id'])
            qty  = int(item['quantity'])
            note = item.get('notes', '')
            period_month = item.get('period_month', datetime.now(timezone.utc).strftime('%Y-%m'))
            tx_date = item.get('transaction_date', datetime.now(timezone.utc).strftime('%Y-%m-%d'))

            if role != 'admin' and bid != my_bid:
                failed.append({'branch_id': bid, 'form_type_id': fid, 'reason': '권한 없음'})
                continue
            if qty <= 0:
                failed.append({'branch_id': bid, 'form_type_id': fid, 'reason': '수량 오류'})
                continue

            cur = conn.execute(
                'SELECT quantity FROM inventory WHERE branch_id=%s AND form_type_id=%s', (bid, fid)
            ).fetchone()
            if not cur or cur['quantity'] < qty:
                failed.append({'branch_id': bid, 'form_type_id': fid,
                               'reason': f'재고 부족 (현재 {cur["quantity"] if cur else 0}개)'})
                continue

            conn.execute(
                'UPDATE inventory SET quantity=quantity-%s, last_updated=NOW() '
                'WHERE branch_id=%s AND form_type_id=%s', (qty, bid, fid)
            )
            conn.execute(
                "INSERT INTO transactions "
                "(type, form_type_id, from_branch_id, quantity, notes, created_by, period_month, transaction_date) "
                "VALUES ('OUT',%s,%s,%s,%s,%s,%s,%s)",
                (fid, bid, qty, note, session['username'], period_month, tx_date)
            )
            # 재고 부족 알림
            inv_after = conn.execute(
                'SELECT i.quantity, i.min_threshold, f.name fn, b.name bn '
                'FROM inventory i JOIN form_types f ON i.form_type_id=f.id '
                'JOIN branches b ON i.branch_id=b.id '
                'WHERE i.branch_id=%s AND i.form_type_id=%s', (bid, fid)
            ).fetchone()
            if inv_after and inv_after['quantity'] <= inv_after['min_threshold']:
                dup = conn.execute(
                    "SELECT id FROM notifications WHERE branch_id=%s AND is_read=0 AND message LIKE %s LIMIT 1",
                    (bid, f'%{inv_after["fn"]}%')
                ).fetchone()
                if not dup:
                    sl = '소진' if inv_after['quantity'] == 0 else '부족'
                    conn.execute(
                        "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
                        (bid, f'[재고{sl}] {inv_after["bn"]} — {inv_after["fn"]} 잔여 {inv_after["quantity"]}개')
                    )
            success.append({'branch_id': bid, 'form_type_id': fid, 'quantity': qty})
        except Exception as e:
            failed.append({'branch_id': item.get('branch_id'), 'form_type_id': item.get('form_type_id'),
                           'reason': str(e)})

    if success:
        conn.commit()
    conn.close()
    return jsonify({'ok': True, 'processed': len(success), 'failed': failed})


@app.route('/admin/access-logs/download')
@login_required
def download_access_logs():
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_required'), 'danger')
        return redirect(url_for('dashboard'))

    import csv
    from io import StringIO

    date_from = request.args.get('from', '')
    date_to   = request.args.get('to', '')
    table     = request.args.get('table', 'access_logs')

    if table not in ('access_logs', 'access_logs_archive'):
        table = 'access_logs'

    conn = get_db()
    params = []
    where  = []
    if date_from:
        where.append('created_at >= %s'); params.append(date_from)
    if date_to:
        where.append('created_at <= %s'); params.append(date_to + ' 23:59:59')

    sql = f'SELECT id, user_id, username, action, target_info, ip_address, created_at FROM {table}'
    if where:
        sql += ' WHERE ' + ' AND '.join(where)
    sql += ' ORDER BY created_at DESC'

    rows = conn.execute(sql, params).fetchall()
    conn.close()

    si = StringIO()
    w = csv.writer(si)
    w.writerow(['ID', '사용자ID', '사용자명', '행위', '대상정보', 'IP주소', '일시'])
    for r in rows:
        w.writerow([r['id'], r['user_id'], r['username'], r['action'],
                    r['target_info'], r['ip_address'], r['created_at']])

    log_action('접속로그_다운로드', f'{table}, {len(rows)}건')

    fname = f'access_logs_{datetime.now(timezone.utc).strftime("%Y%m%d%H%M%S")}.csv'
    return send_file(
        BytesIO(si.getvalue().encode('utf-8-sig')),
        as_attachment=True, download_name=fname,
        mimetype='text/csv'
    )


@app.route('/admin/purge-old-data', methods=['POST'])
@login_required
def purge_old_data():
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.admin_required')}), 403

    conn = get_db()
    results = {}

    # 5년(1826일) 이전 거래 이력 삭제
    r = conn.execute(
        "DELETE FROM transactions WHERE created_at < NOW() - INTERVAL '5 years' RETURNING id"
    ).fetchall()
    results['transactions'] = len(r)

    # 5년 이전 접속 로그 삭제 (1년 보관 의무이므로 5년은 충분히 보관 후 파기)
    r = conn.execute(
        "DELETE FROM access_logs WHERE created_at < NOW() - INTERVAL '5 years' RETURNING id"
    ).fetchall()
    results['access_logs'] = len(r)

    conn.commit()

    log_action('5년경과데이터파기', f"transactions:{results['transactions']}건, logs:{results['access_logs']}건")
    conn.close()

    return jsonify({'ok': True, 'purged': results})


# ── 운송양식 공급 신청 시스템 ──────────────────────────────────────────────────

@app.route('/admin/form-supply/settings', methods=['GET', 'POST'])
@login_required
def form_supply_settings():
    """관리자 — 운송양식 신청 기간 설정"""
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    # lazy migration — 컬럼이 없으면 즉시 추가
    try:
        if USE_SQLITE:
            _cols = [r[1] for r in conn.execute('PRAGMA table_info(form_supply_settings)').fetchall()]
            if 'title' not in _cols:
                conn.execute("ALTER TABLE form_supply_settings ADD COLUMN title TEXT NOT NULL DEFAULT ''")
            if 'eligible_branch_ids' not in _cols:
                conn.execute("ALTER TABLE form_supply_settings ADD COLUMN eligible_branch_ids TEXT NOT NULL DEFAULT ''")
            _cols2 = [r[1] for r in conn.execute('PRAGMA table_info(form_supply_requests)').fetchall()]
            if 'period_title' not in _cols2:
                conn.execute("ALTER TABLE form_supply_requests ADD COLUMN period_title TEXT NOT NULL DEFAULT ''")
            _cols3 = [r[1] for r in conn.execute('PRAGMA table_info(catalog_settings)').fetchall()]
            if 'eligible_branch_ids' not in _cols3:
                conn.execute("ALTER TABLE catalog_settings ADD COLUMN eligible_branch_ids TEXT NOT NULL DEFAULT ''")
        else:
            conn.execute("ALTER TABLE form_supply_settings ADD COLUMN IF NOT EXISTS title TEXT NOT NULL DEFAULT ''")
            conn.execute("ALTER TABLE form_supply_settings ADD COLUMN IF NOT EXISTS eligible_branch_ids TEXT NOT NULL DEFAULT ''")
            conn.execute("ALTER TABLE form_supply_requests ADD COLUMN IF NOT EXISTS period_title TEXT NOT NULL DEFAULT ''")
            conn.execute("ALTER TABLE catalog_settings ADD COLUMN IF NOT EXISTS eligible_branch_ids TEXT NOT NULL DEFAULT ''")
        conn.commit()
    except Exception as _me:
        app.logger.warning(f'[lazy-migrate] {_me}')
        try: conn.rollback()
        except Exception: pass

    active_tab = request.args.get('tab', 'form')

    if request.method == 'POST':
        supply_type  = request.form.get('supply_type', 'form')
        period_title = request.form.get('period_title', '').strip()
        period_start = request.form.get('period_start', '').strip()
        period_end   = request.form.get('period_end', '').strip()
        is_enabled   = 1 if request.form.get('is_enabled') else 0

        if not period_start or not period_end:
            flash(T('flash.date_range_required'), 'danger')
            conn.close()
            return redirect(url_for('form_supply_settings', tab=supply_type))
        if period_start > period_end:
            flash(T('flash.date_range_invalid'), 'danger')
            conn.close()
            return redirect(url_for('form_supply_settings', tab=supply_type))

        all_branches = request.form.get('all_branches') == '1'
        eligible_branch_ids = '' if all_branches else ','.join(request.form.getlist('eligible_branch_ids'))

        if supply_type == 'catalog':
            conn.execute(
                f"INSERT INTO catalog_settings (title, period_start, period_end, is_enabled, created_by, updated_at, eligible_branch_ids) "
                f"VALUES ({ph},{ph},{ph},{ph},{ph},{now_sql},{ph})",
                (period_title, period_start, period_end, is_enabled, session['username'], eligible_branch_ids)
            )
            log_action('운송아이템_신청기간_설정', f'[{period_title}] {period_start}~{period_end} (활성:{is_enabled}, 대상지점:{eligible_branch_ids or "전체"})')
            flash(_get_T()('srv.period_saved'), 'success')
        else:
            conn.execute(
                f"INSERT INTO form_supply_settings (title, period_start, period_end, is_enabled, created_by, updated_at, eligible_branch_ids) "
                f"VALUES ({ph},{ph},{ph},{ph},{ph},{now_sql},{ph})",
                (period_title, period_start, period_end, is_enabled, session['username'], eligible_branch_ids)
            )
            log_action('운송양식_신청기간_설정', f'[{period_title}] {period_start}~{period_end} (활성:{is_enabled}, 대상지점:{eligible_branch_ids or "전체"})')
            flash(T('flash.period_settings_saved'), 'success')

        conn.commit()
        conn.close()
        return redirect(url_for('form_supply_settings', tab=supply_type))

    # 지점 목록 (신청가능지점 선택용 — 매트릭스와 동일한 3그룹)
    branches_gimpo, branches_city, branches_incheon = _matrix_branch_groups(conn)
    branch_groups = [
        ('gimpo', _get_T()('matrix.gimpo'), branches_gimpo),
        ('city', _get_T()('matrix.city'), branches_city),
        ('incheon', _get_T()('matrix.incheon'), branches_incheon),
    ]
    branch_code_map = {b['id']: b['code'] for grp in (branches_gimpo, branches_city, branches_incheon) for b in grp}

    def _eligible_summary(raw_ids):
        ids = [int(x) for x in (raw_ids or '').split(',') if x.strip().isdigit()]
        if not ids:
            return {'ids': [], 'codes': [], 'is_all': True}
        return {'ids': ids, 'codes': [branch_code_map.get(i, '?') for i in ids], 'is_all': False}

    # GET — 운송양식 설정 이력
    current = conn.execute(
        'SELECT * FROM form_supply_settings ORDER BY id DESC LIMIT 1'
    ).fetchone()
    current_eligible = _eligible_summary(dict(current).get('eligible_branch_ids') if current else None)
    settings_history = conn.execute(
        'SELECT * FROM form_supply_settings ORDER BY id DESC LIMIT 50'
    ).fetchall()
    history_list = []
    for s in settings_history:
        d = dict(s)
        d['created_at'] = d.get('updated_at')
        d['eligible'] = _eligible_summary(d.get('eligible_branch_ids'))
        history_list.append(d)
    form_types = conn.execute(
        'SELECT * FROM form_types ORDER BY (CASE WHEN request_hidden THEN 1 ELSE 0 END), sort_order'
    ).fetchall()

    # 운송아이템 설정 이력
    try:
        catalog_current = conn.execute('SELECT * FROM catalog_settings ORDER BY id DESC LIMIT 1').fetchone()
        catalog_history_raw = conn.execute('SELECT * FROM catalog_settings ORDER BY id DESC LIMIT 50').fetchall()
        catalog_history = []
        for s in catalog_history_raw:
            d = dict(s)
            d['eligible'] = _eligible_summary(d.get('eligible_branch_ids'))
            catalog_history.append(d)
    except Exception:
        catalog_current, catalog_history = None, []
    catalog_current_eligible = _eligible_summary(dict(catalog_current).get('eligible_branch_ids') if catalog_current else None)

    conn.close()
    return render_template('form_supply_settings.html',
                           current=current,
                           current_eligible=current_eligible,
                           settings_history=history_list,
                           form_types=form_types,
                           catalog_current=catalog_current,
                           catalog_current_eligible=catalog_current_eligible,
                           catalog_history=catalog_history,
                           branch_groups=branch_groups,
                           active_tab=active_tab)


@app.route('/admin/form-supply/settings/<int:setting_id>/edit', methods=['POST'])
@login_required
def form_supply_setting_edit(setting_id):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403
    data = request.get_json(force=True)
    title        = data.get('title', '').strip()
    period_start = data.get('period_start', '').strip()
    period_end   = data.get('period_end', '').strip()
    is_enabled   = 1 if data.get('is_enabled') else 0
    eligible_branch_ids = ','.join(str(int(i)) for i in (data.get('eligible_branch_ids') or []))
    if not period_start or not period_end or period_start > period_end:
        return jsonify({'ok': False, 'error': T('flash.invalid_date')}), 400
    ph = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"
    try:
        conn = get_db()
        conn.execute(
            f'UPDATE form_supply_settings SET title={ph}, period_start={ph}, period_end={ph}, is_enabled={ph}, '
            f'updated_at={now_sql}, eligible_branch_ids={ph} WHERE id={ph}',
            (title, period_start, period_end, is_enabled, eligible_branch_ids, setting_id)
        )
        conn.commit()
        conn.close()
        log_action('운송양식_신청기간_수정', f'#{setting_id} [{title}] {period_start}~{period_end}')
        return jsonify({'ok': True})
    except Exception as e:
        app.logger.error(f'[setting_edit] {e}')
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/admin/form-supply/settings/<int:setting_id>/delete', methods=['POST'])
@login_required
def form_supply_setting_delete(setting_id):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403
    ph = '%s' if not USE_SQLITE else '?'
    try:
        conn = get_db()
        conn.execute(f'DELETE FROM form_supply_settings WHERE id={ph}', (setting_id,))
        conn.commit()
        conn.close()
        log_action('운송양식_신청기간_삭제', f'#{setting_id}')
        return jsonify({'ok': True})
    except Exception as e:
        app.logger.error(f'[setting_delete] {e}')
        return jsonify({'ok': False, 'error': str(e)}), 500


# ── 운송아이템 신청 기간 설정 (구 URL 호환 리다이렉트) ────────────────────────

@app.route('/admin/catalog/settings', methods=['GET', 'POST'])
@login_required
def catalog_item_settings():
    """구 URL 호환 — 신청 기간 설정(운송아이템 탭)으로 리다이렉트"""
    return redirect(url_for('form_supply_settings', tab='catalog'))


@app.route('/admin/catalog/settings/<int:setting_id>/edit', methods=['POST'])
@login_required
def catalog_item_setting_edit(setting_id):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403
    data = request.get_json(force=True)
    title        = data.get('title', '').strip()
    period_start = data.get('period_start', '').strip()
    period_end   = data.get('period_end', '').strip()
    is_enabled   = 1 if data.get('is_enabled') else 0
    eligible_branch_ids = ','.join(str(int(i)) for i in (data.get('eligible_branch_ids') or []))
    if not period_start or not period_end or period_start > period_end:
        return jsonify({'ok': False, 'error': T('flash.invalid_date')}), 400
    ph = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"
    try:
        conn = get_db()
        conn.execute(
            f'UPDATE catalog_settings SET title={ph}, period_start={ph}, period_end={ph}, is_enabled={ph}, '
            f'updated_at={now_sql}, eligible_branch_ids={ph} WHERE id={ph}',
            (title, period_start, period_end, is_enabled, eligible_branch_ids, setting_id)
        )
        conn.commit()
        conn.close()
        log_action('운송아이템_신청기간_수정', f'#{setting_id} [{title}] {period_start}~{period_end}')
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/admin/catalog/settings/<int:setting_id>/delete', methods=['POST'])
@login_required
def catalog_item_setting_delete(setting_id):
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403
    ph = '%s' if not USE_SQLITE else '?'
    try:
        conn = get_db()
        conn.execute(f'DELETE FROM catalog_settings WHERE id={ph}', (setting_id,))
        conn.commit()
        conn.close()
        log_action('운송아이템_신청기간_삭제', f'#{setting_id}')
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


_MATRIX_GIMPO_ORDER = {
    'CJJ': 0, 'CJU': 1, 'GMP': 2, 'PUS': 3, 'TAE': 4, 'TSA': 5, 'TPE': 6, 'KMJ': 7,
}
_MATRIX_CITY_ORDER = {
    '광명역': 0, '서울역': 1, '이지드랍': 2,
}
_MATRIX_INCHEON_ORDER = {
    'ICN': 0, 'ALA': 1, 'CNX': 2, 'CXR': 3, 'MDC': 4, 'CTS': 5, 'FUK': 6, 'KIX': 7,
    'NRT': 8, 'OKA': 9, 'TKS': 10, 'HKG': 11, 'PVG': 12, 'YNT': 13, 'BKK': 14,
    'CGO': 15, 'DAD': 16, 'KOJ': 17, 'PQC': 18, 'YNJ': 19, 'HGH': 20, 'XMN': 21,
}


def _matrix_branch_groups(conn):
    """전체지점 매트릭스용 지점 3분류: 김포공항 / 도심공항 / 인천공항.
    지점의 DOM/INTL 구분과 무관하게, 실제 캡처(엑셀) 기준 물리적 출발 거점으로 재그룹핑한다.
    예) TSA/TPE/KMJ는 DB상 type=INTL이지만 김포공항 발 노선이라 김포공항 그룹에 포함.
    """
    rows = conn.execute(
        "SELECT id, code, name, type FROM branches WHERE type IN ('DOM', 'INTL')"
    ).fetchall()

    gimpo, city, incheon = [], [], []
    for b in rows:
        code = b['code']
        if code in _MATRIX_GIMPO_ORDER:
            gimpo.append(b)
        elif code in _MATRIX_CITY_ORDER:
            city.append(b)
        elif code in _MATRIX_INCHEON_ORDER:
            incheon.append(b)
        elif b['type'] == 'DOM':
            gimpo.append(b)
        else:
            incheon.append(b)

    gimpo.sort(key=lambda b: (_MATRIX_GIMPO_ORDER.get(b['code'], 999), b['code']))
    city.sort(key=lambda b: (_MATRIX_CITY_ORDER.get(b['code'], 999), b['code']))
    incheon.sort(key=lambda b: (_MATRIX_INCHEON_ORDER.get(b['code'], 999), b['code']))
    return gimpo, city, incheon


def _matrix_excel_group_defs(branches_gimpo, branches_city, branches_incheon):
    """매트릭스 엑셀 내보내기용 3그룹(김포공항/도심공항/인천공항) 정의: (라벨, 지점목록, 헤더색, 코드색)."""
    return [
        (_get_T()('matrix.gimpo'), branches_gimpo,   '1D4ED8', '2563EB'),
        (_get_T()('matrix.city'), branches_city,    '15803D', '16A34A'),
        (_get_T()('matrix.incheon'), branches_incheon, '6D28D9', '7C3AED'),
    ]


def _write_matrix_excel_headers(ws, groups, fill, font, center, border, gray2, start_col=2):
    """행1(그룹 라벨)/행2(지점 코드+소계) 헤더를 그려주고, (총 데이터열 수, [(그룹 시작열, [branch_id,...]), ...])를 반환."""
    col = start_col
    col_info = []
    for label, branches, hdr_color, code_color in groups:
        group_start = col
        if branches:
            end_col = group_start + len(branches)
            ws.merge_cells(start_row=1, start_column=group_start, end_row=1, end_column=end_col)
            c = ws.cell(1, group_start, label)
            c.fill = fill(hdr_color); c.font = font(True, 'FFFFFF', 9)
            c.alignment = center(); c.border = border
        for b in branches:
            cc = ws.cell(2, col, b['code'])
            cc.fill = fill(code_color); cc.font = font(True, 'FFFFFF', 8)
            cc.alignment = center(); cc.border = border
            col += 1
        cc = ws.cell(2, col, '소계')
        cc.fill = fill(gray2); cc.font = font(True, 'FFFFFF', 8)
        cc.alignment = center(); cc.border = border
        col += 1
        col_info.append((group_start, [b['id'] for b in branches]))
    return col - start_col, col_info


def _write_matrix_excel_data_row(ws_ref, r, label_text, data_dict, col_info, fill, font, center, left, border, gray):
    """매트릭스 엑셀 데이터 한 행(라벨 + 그룹별 지점 수량 + 그룹별 소계)을 기록."""
    c = ws_ref.cell(r, 1, label_text)
    c.font = font(False, '374151', 9); c.alignment = left(); c.border = border
    for group_start, bids in col_info:
        col = group_start
        total = 0
        for bid in bids:
            qty = data_dict.get(bid, 0)
            total += qty
            cc = ws_ref.cell(r, col, qty if qty else '')
            cc.font = font(True, '15803D', 9) if qty else font(False, 'AAAAAA', 8)
            cc.alignment = center(); cc.border = border
            col += 1
        cc = ws_ref.cell(r, col, total if total else '')
        cc.fill = fill(gray); cc.font = font(True, '1E293B', 9)
        cc.alignment = center(); cc.border = border


def _catalog_matrix_data(conn):
    """카탈로그(운송아이템) 승인 건 전 지점 매트릭스용 데이터 조회 + 가공.
    페이지 렌더와 엑셀 내보내기에서 공통으로 사용."""
    catalog_items = conn.execute(
        "SELECT code, name FROM catalog_defs WHERE user_deleted IS NOT TRUE ORDER BY sort_order"
    ).fetchall()
    known_codes = {c['code'] for c in catalog_items}

    branches_gimpo, branches_city, branches_incheon = _matrix_branch_groups(conn)

    rows = conn.execute(
        "SELECT ri.id AS item_id, r.id AS req_id, ri.item_code, COALESCE(cd.name, ri.item_name) AS item_name, "
        "r.branch_id, ri.quantity, r.created_at, r.updated_at AS processed_at, r.status, ri.item_status "
        "FROM catalog_request_items ri "
        "JOIN catalog_requests r ON r.id = ri.request_id "
        "LEFT JOIN catalog_defs cd ON cd.code = ri.item_code "
        "WHERE (r.status = 'approved' OR (r.status = 'partial' AND ri.item_status = 'approved')) "
        "ORDER BY r.created_at"
    ).fetchall()

    # 삭제되었거나 카탈로그에 없는(커스텀 신규 항목 등) 코드는 목록 끝에 추가
    prices = _get_catalog_prices(conn)
    matrix_items = [dict(c, unit_price=prices.get(c['code'], 0)) for c in catalog_items]
    for row in rows:
        if row['item_code'] not in known_codes:
            known_codes.add(row['item_code'])
            matrix_items.append({'code': row['item_code'], 'name': row['item_name'],
                                 'unit_price': prices.get(row['item_code'], 0)})

    # 신청 기간 이력 — catalog_requests엔 기간 제목 컬럼이 없어 신청일 기준으로 소급 추론
    settings_hist = conn.execute(
        "SELECT title, period_start, period_end FROM catalog_settings "
        "WHERE title IS NOT NULL AND title != '' ORDER BY period_start"
    ).fetchall()
    settings_list = [dict(s) for s in settings_hist]

    def resolve_period(row):
        # 신청일은 UTC 로 저장 → 한국 시간 날짜로 비교
        date_str = dt_filter(row['created_at'], '%Y-%m-%d') if row['created_at'] else ''
        if not date_str:
            return ''
        # 신청일 → 안 맞으면 처리일(승인일) 순으로, 그 날짜가 들어가는 신청 기간에 넣음
        proc_str = dt_filter(row['processed_at'], '%Y-%m-%d') if row['processed_at'] else ''
        for d in (date_str, proc_str):
            if not d:
                continue
            for s in settings_list:
                ps = str(s['period_start'])[:10]
                pe = str(s['period_end'])[:10]
                if ps <= d <= pe and s['title']:
                    return s['title']
        return _get_T()('matrix.no_period')   # 어느 신청 기간에도 안 맞는 건도 빠지지 않게

    seen_t: set = set()
    period_titles: list = []
    resolved_rows = []
    for row in rows:
        t = resolve_period(row)
        resolved_rows.append((row, t))
        if t and t not in seen_t:
            seen_t.add(t)
            period_titles.append(t)

    return matrix_items, branches_gimpo, branches_city, branches_incheon, resolved_rows, period_titles


@app.route('/admin/catalog/matrix')
@login_required
def catalog_matrix():
    """관리자 — 전 지점 운송아이템 신청 현황 매트릭스"""
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    _ensure_catalog_table()
    conn = get_db()
    matrix_items, branches_gimpo, branches_city, branches_incheon, resolved_rows, period_titles = _catalog_matrix_data(conn)
    conn.close()

    def build_pivot(filtered_pairs):
        p = {it['code']: {} for it in matrix_items}
        for row, _ in filtered_pairs:
            code = row['item_code']
            bid  = row['branch_id']
            if code not in p:
                continue
            if bid not in p[code]:
                p[code][bid] = []
            raw = str(row['created_at'] or '')
            date_label = raw[5:10].replace('-', '.')
            p[code][bid].append({'qty': row['quantity'], 'date': date_label, 'status': row['status']})
        return p

    pivot_all      = build_pivot(resolved_rows)
    pivot_by_title = {
        t: build_pivot([(r, rt) for r, rt in resolved_rows if rt == t])
        for t in period_titles
    }

    return render_template('catalog_matrix.html',
                           matrix_items=matrix_items,
                           branches_gimpo=branches_gimpo,
                           branches_city=branches_city,
                           branches_incheon=branches_incheon,
                           pivot_all=pivot_all,
                           pivot_by_title=pivot_by_title,
                           period_titles=period_titles)


@app.route('/admin/catalog/matrix/export')
@login_required
def catalog_matrix_export():
    """카탈로그 매트릭스 엑셀 다운로드"""
    T = _get_T()
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    period_param = request.args.get('period', 'ALL').strip()

    _ensure_catalog_table()
    conn = get_db()
    matrix_items, branches_gimpo, branches_city, branches_incheon, resolved_rows, period_titles = _catalog_matrix_data(conn)
    conn.close()

    def build_pivot(filtered_pairs):
        p = {it['code']: {} for it in matrix_items}
        for row, _ in filtered_pairs:
            code = row['item_code']
            bid  = row['branch_id']
            if code not in p:
                continue
            if bid not in p[code]:
                p[code][bid] = 0
            p[code][bid] += row['quantity']
        return p

    if period_param == 'ALL':
        pivot = build_pivot(resolved_rows)
        export_periods = period_titles
    else:
        pivot = build_pivot([(r, rt) for r, rt in resolved_rows if rt == period_param])
        export_periods = [period_param] if period_param in period_titles else []

    # ── 스타일 정의 ──────────────────────────────────────────────
    def _fill(hex_color):
        return PatternFill('solid', fgColor=hex_color.lstrip('#'))

    def _font(bold=False, color='000000', size=9):
        return Font(bold=bold, color=color, size=size)

    def _center():
        return Alignment(horizontal='center', vertical='center', wrap_text=True)

    def _left():
        return Alignment(horizontal='left', vertical='center', wrap_text=True)

    thin = Side(style='thin', color='D1D5DB')
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

    NAVY  = '1E293B'; WHITE = 'FFFFFF'
    GRAY  = 'F8FAFC'; GRAY2 = '334155'
    DIVBG = '1E293B'

    # ── 워크북 생성 ──────────────────────────────────────────────
    wb = Workbook()
    ws = wb.active
    sheet_title = period_param if period_param != 'ALL' else '전체 기간'
    ws.title = sheet_title[:31]

    groups = _matrix_excel_group_defs(branches_gimpo, branches_city, branches_incheon)

    # 열 너비
    total_data_cols = len(branches_gimpo) + 1 + len(branches_city) + 1 + len(branches_incheon) + 1
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 11
    for col_idx in range(3, 3 + total_data_cols):
        ws.column_dimensions[get_column_letter(col_idx)].width = 9
    QTY_COL, AMT_COL = 3 + total_data_cols, 4 + total_data_cols
    ws.column_dimensions[get_column_letter(QTY_COL)].width = 9
    ws.column_dimensions[get_column_letter(AMT_COL)].width = 14
    for col_, txt in ((2, '단가'), (QTY_COL, '합계'), (AMT_COL, '금액')):
        ws.merge_cells(start_row=1, start_column=col_, end_row=2, end_column=col_)
        c_ = ws.cell(1, col_, txt)
        c_.fill = _fill(NAVY); c_.font = _font(True, WHITE, 9); c_.alignment = _center(); c_.border = border_thin
        ws.cell(2, col_).border = border_thin

    # ── 행 1: 그룹 헤더 (아이템명 | 김포공항 | 도심공항 | 인천공항) ─────────────────
    ws.row_dimensions[1].height = 20
    cell = ws.cell(1, 1, '아이템명')
    cell.fill = _fill(NAVY); cell.font = _font(True, WHITE, 9)
    cell.alignment = _center(); cell.border = border_thin

    # ── 행 2: 지점 코드 헤더 ────────────────────────────────────
    ws.row_dimensions[2].height = 18
    cell = ws.cell(2, 1, '')
    cell.fill = _fill(NAVY); cell.border = border_thin

    total_data_cols, col_info = _write_matrix_excel_headers(
        ws, groups, _fill, _font, _center, border_thin, GRAY2, start_col=3
    )
    WON = '#,##0'

    # ── 데이터 행 ────────────────────────────────────────────────
    cur_row = 3

    def write_data_rows(ws_ref, pv, start_row):
        r = start_row
        grand = 0
        for it in matrix_items:
            ws_ref.row_dimensions[r].height = 15
            it_data = pv.get(it['code'], {})
            _write_matrix_excel_data_row(
                ws_ref, r, it['name'], it_data, col_info,
                _fill, _font, _center, _left, border_thin, GRAY
            )
            price = it.get('unit_price') or 0
            qty = sum(it_data.values())
            amt = qty * price
            grand += amt
            for col_, v, bold in ((2, price or '', False), (QTY_COL, qty or '', True), (AMT_COL, amt or '', True)):
                c_ = ws_ref.cell(r, col_, v)
                c_.font = _font(bold, '1E293B', 9); c_.border = border_thin
                c_.alignment = Alignment(horizontal='right', vertical='center')
                if col_ != QTY_COL:
                    c_.number_format = WON
            r += 1
        # 금액 합계 행
        ws_ref.merge_cells(start_row=r, start_column=1, end_row=r, end_column=QTY_COL)
        c_ = ws_ref.cell(r, 1, '금액 합계')
        c_.fill = _fill(GRAY); c_.font = _font(True, '1E293B', 9); c_.alignment = Alignment(horizontal='right', vertical='center')
        c_ = ws_ref.cell(r, AMT_COL, grand)
        c_.fill = _fill(GRAY); c_.font = _font(True, 'B91C1C', 9); c_.number_format = WON; c_.border = border_thin
        c_.alignment = Alignment(horizontal='right', vertical='center')
        return r + 1

    if period_param == 'ALL' and export_periods:
        for t in export_periods:
            ws.row_dimensions[cur_row].height = 16
            ws.merge_cells(start_row=cur_row, start_column=1,
                           end_row=cur_row,   end_column=AMT_COL)
            c = ws.cell(cur_row, 1, f'  {t}')
            c.fill = _fill(DIVBG); c.font = _font(True, WHITE, 9)
            c.alignment = _left(); c.border = border_thin
            cur_row += 1

            period_pairs = [(r, rt) for r, rt in resolved_rows if rt == t]
            period_pivot = build_pivot(period_pairs)
            cur_row = write_data_rows(ws, period_pivot, cur_row)
    elif period_param == 'ALL':
        cur_row = write_data_rows(ws, pivot, cur_row)
    else:
        if export_periods:
            ws.row_dimensions[cur_row].height = 16
            ws.merge_cells(start_row=cur_row, start_column=1,
                           end_row=cur_row,   end_column=AMT_COL)
            c = ws.cell(cur_row, 1, f'  {export_periods[0]}')
            c.fill = _fill(DIVBG); c.font = _font(True, WHITE, 9)
            c.alignment = _left(); c.border = border_thin
            cur_row += 1
        cur_row = write_data_rows(ws, pivot, cur_row)

    ws.freeze_panes = 'C3'

    # ── 두 번째 시트: 신청 상세 (요청사유·요청언어·요청 문구·추가 입력 항목·시안 이미지) ──
    if period_param == 'ALL':
        detail_pairs = resolved_rows
    else:
        detail_pairs = [(r, rt) for r, rt in resolved_rows if rt == period_param]
    _write_catalog_detail_sheet(wb, [(dict(r), rt) for r, rt in detail_pairs],
                                _fill, _font, _center, _left, border_thin, NAVY, WHITE)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'운송아이템신청현황_{sheet_title}.xlsx'
    )


def _write_catalog_detail_sheet(wb, pairs, _fill, _font, _center, _left, border, NAVY, WHITE):
    """승인된 운송아이템 신청 항목을 한 줄씩: 신청 정보 + 커스텀 요청 내용 + 시안 이미지(셀에 삽입)."""
    import base64, json
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet('신청 상세')
    headers = [('기간', 16), ('신청번호', 9), ('지점코드', 9), ('지점명', 12), ('신청일', 12), ('아이템', 26),
               ('구분', 12), ('수량', 7), ('요청사유', 30), ('요청언어', 16), ('요청 문구', 30),
               ('추가 입력 항목', 30), ('전체 요청사항', 30), ('시안 이미지', 36)]
    for c, (h, w) in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = _fill(NAVY); cell.font = _font(True, WHITE, 9); cell.alignment = _center(); cell.border = border
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[1].height = 20
    ws.freeze_panes = 'A2'
    if not pairs:
        return
    conn = get_db()
    try:
        ids = [r['item_id'] for r, _ in pairs]
        ph = ','.join(['%s'] * len(ids))
        det = {d['id']: dict(d) for d in conn.execute(
            'SELECT ri.id, ri.item_cat, ri.request_reason, ri.request_lang, ri.custom_text, ri.custom_img_data, '
            'r.notes, b.code AS branch_code, b.name AS branch_name, COALESCE(f.custom_fields_answer, \'\') AS answers '
            'FROM catalog_request_items ri JOIN catalog_requests r ON r.id = ri.request_id '
            'LEFT JOIN branches b ON b.id = r.branch_id '
            f'LEFT JOIN catalog_request_item_fields f ON f.request_item_id = ri.id WHERE ri.id IN ({ph})',
            tuple(ids)).fetchall()}
    finally:
        conn.close()
    IMG_COL = len(headers)
    for i, (r, period) in enumerate(pairs, 2):
        d = det.get(r['item_id'], {})
        try:
            ans = json.loads(d.get('answers') or '{}')
        except Exception:
            ans = {}
        ans_txt = '\n'.join(f'{k}: {v}' for k, v in ans.items() if str(v).strip())
        vals = [period or '-', r['req_id'], d.get('branch_code', ''), d.get('branch_name', ''),
                dt_filter(r['created_at'], '%Y-%m-%d'), r['item_name'], d.get('item_cat') or '', r['quantity'],
                d.get('request_reason') or '', d.get('request_lang') or '', d.get('custom_text') or '',
                ans_txt, d.get('notes') or '', '']
        for c, v in enumerate(vals, 1):
            cell = ws.cell(i, c, v)
            cell.font = _font(size=9); cell.border = border
            cell.alignment = _center() if c in (2, 3, 5, 8) else _left()
        ws.row_dimensions[i].height = 30
        img_data = d.get('custom_img_data') or ''
        if img_data.startswith('data:image') and ',' in img_data:
            try:
                from PIL import Image as PILImage
                from openpyxl.drawing.image import Image as XLImage
                im = PILImage.open(BytesIO(base64.b64decode(img_data.split(',', 1)[1])))
                im = im.convert('RGBA') if im.mode in ('P', 'LA') else im
                im.thumbnail((240, 180))
                out = BytesIO(); im.save(out, format='PNG'); out.seek(0)
                xl = XLImage(out)
                xl.anchor = f'{get_column_letter(IMG_COL)}{i}'
                ws.add_image(xl)
                ws.row_dimensions[i].height = max(30, im.size[1] * 0.75 + 6)
            except Exception as e:
                ws.cell(i, IMG_COL, f'(이미지 변환 실패: {type(e).__name__})')


@app.route('/admin/form-type/<int:form_id>/memo', methods=['POST'])
@login_required
def admin_form_type_memo(form_id):
    T = _get_T()
    if session.get('role') != 'admin':
        return {'ok': False, 'error': T('flash.no_permission')}, 403
    memo = request.get_json(force=True).get('memo', '').strip()
    ph = '%s' if not USE_SQLITE else '?'
    conn = get_db()
    conn.execute(f'UPDATE form_types SET memo={ph} WHERE id={ph}', (memo, form_id))
    conn.commit()
    conn.close()
    return {'ok': True}


@app.route('/admin/form-type/<int:form_id>/delete', methods=['POST'])
@login_required
def admin_form_type_delete(form_id):
    """양식을 신청 화면에서만 숨김 — 입고/출고/매트릭스에는 계속 노출되고
    기존 입출고·신청 이력도 그대로 보존된다. 복원 시 신청 화면에도 다시 노출된다."""
    T = _get_T()
    if session.get('role') != 'admin':
        return {'ok': False, 'error': T('flash.no_permission')}, 403
    ph = '%s' if not USE_SQLITE else '?'
    hide_val = '1' if USE_SQLITE else 'TRUE'
    conn = get_db()
    row = conn.execute(f'SELECT name FROM form_types WHERE id={ph}', (form_id,)).fetchone()
    if not row:
        conn.close()
        return {'ok': False, 'error': 'not found'}, 404
    conn.execute(f'UPDATE form_types SET request_hidden={hide_val} WHERE id={ph}', (form_id,))
    conn.commit()
    conn.close()
    log_action('운송양식_신청숨김', row['name'])
    return {'ok': True}


@app.route('/admin/form-type/<int:form_id>/restore', methods=['POST'])
@login_required
def admin_form_type_restore(form_id):
    """신청 화면에서 숨겨진 양식을 다시 노출."""
    T = _get_T()
    if session.get('role') != 'admin':
        return {'ok': False, 'error': T('flash.no_permission')}, 403
    ph = '%s' if not USE_SQLITE else '?'
    hide_val = '0' if USE_SQLITE else 'FALSE'
    conn = get_db()
    row = conn.execute(f'SELECT name FROM form_types WHERE id={ph}', (form_id,)).fetchone()
    if not row:
        conn.close()
        return {'ok': False, 'error': 'not found'}, 404
    conn.execute(f'UPDATE form_types SET request_hidden={hide_val} WHERE id={ph}', (form_id,))
    conn.commit()
    conn.close()
    log_action('운송양식_신청복원', row['name'])
    return {'ok': True}


@app.route('/api/form-supply/period')
@login_required
def api_form_supply_period():
    """현재 신청 기간 상태 API"""
    period = _get_active_supply_period()
    if period:
        return jsonify({
            'active': True,
            'id': period['id'],
            'period_start': period['period_start'],
            'period_end':   period['period_end'],
        })
    # 활성 기간이 없을 때 가장 최근 설정 정보 반환
    conn = get_db()
    latest = conn.execute(
        'SELECT * FROM form_supply_settings ORDER BY id DESC LIMIT 1'
    ).fetchone()
    conn.close()
    if latest:
        return jsonify({
            'active': False,
            'id': latest['id'],
            'period_start': latest['period_start'],
            'period_end':   latest['period_end'],
        })
    return jsonify({'active': False})


@app.route('/form-supply/request', methods=['GET', 'POST'])
@login_required
def form_supply_request():
    """직원 — 운송양식 신청"""
    T = _get_T()
    role = session.get('role')
    bid  = session.get('branch_id')

    if role == 'admin':
        flash(T('flash.admin_redirect_to_settings'), 'info')
        return redirect(url_for('form_supply_settings'))
    if not bid:
        flash(T('flash.no_branch'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    # 활성 기간 / 최근 설정 조회 (템플릿용)
    today = datetime.now(_KST).strftime('%Y-%m-%d')
    latest = conn.execute(
        'SELECT * FROM form_supply_settings ORDER BY id DESC LIMIT 1'
    ).fetchone()
    period_ctx = None
    if latest:
        d = dict(latest)
        d['in_range'] = (
            str(d.get('period_start', '')) <= today <= str(d.get('period_end', ''))
        )
        d['eligible'] = _branch_eligible_for_period(d, bid)
        period_ctx = d

    if request.method == 'POST':
        # 서버사이드 기간 검증
        active = _get_active_supply_period(bid)
        if not active:
            flash(T('flash.not_in_period'), 'danger')
            conn.close()
            return redirect(url_for('form_supply_request'))

        notes = request.form.get('notes', '').strip()

        # qty_<form_type_id> 필드 수집
        items = []
        # 활성이고 '신청 숨김'이 아닌 양식만 받음 — 숨김 전에 열어둔 화면 등으로 보내도 서버에서 걸러냄
        for ft in conn.execute('SELECT id FROM form_types WHERE is_active AND NOT request_hidden').fetchall():
            fid = ft['id']
            raw = request.form.get(f'qty_{fid}', '').strip()
            if not raw:
                continue
            try:
                q = int(raw)
            except ValueError:
                continue
            if q >= 1:
                items.append((fid, min(q, 9999)))

        if not items:
            flash(T('flash.min_one_form'), 'danger')
            conn.close()
            return redirect(url_for('form_supply_request'))

        # 현재 기간 제목 가져오기
        p_title = (active.get('title') or '') if isinstance(active, dict) else (active['title'] if 'title' in active.keys() else '')

        # 신청서 INSERT
        if USE_SQLITE:
            cur = conn.execute(
                f"INSERT INTO form_supply_requests (branch_id, status, notes, period_title, requested_by, created_at, updated_at) "
                f"VALUES ({ph},'pending',{ph},{ph},{ph},{now_sql},{now_sql})",
                (bid, notes, p_title, session['username'])
            )
            req_id = cur.lastrowid
        else:
            row = conn.execute(
                "INSERT INTO form_supply_requests (branch_id, status, notes, period_title, requested_by) "
                "VALUES (%s,'pending',%s,%s,%s) RETURNING id",
                (bid, notes, p_title, session['username'])
            ).fetchone()
            req_id = row['id']

        # 항목 INSERT
        for fid, q in items:
            conn.execute(
                f"INSERT INTO form_supply_request_items (request_id, form_type_id, quantity) "
                f"VALUES ({ph},{ph},{ph})",
                (req_id, fid, q)
            )

        # 관리자 알림 — admin 사용자의 branch_id가 NULL일 수 있어 신청 지점에 사본 알림만 남김
        b_name_row = conn.execute('SELECT name FROM branches WHERE id=%s', (bid,)).fetchone()
        b_name = b_name_row['name'] if b_name_row else f'지점#{bid}'
        msg = f"[운송양식 신청] {b_name} — {len(items)}종 신청 (#{req_id})"
        conn.execute(
            "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
            (bid, msg)
        )
        conn.commit()
        log_action('운송양식_신청', f'#{req_id} {len(items)}종')
        flash(T('flash.form_request_done').format(count=len(items), id=req_id), 'success')
        conn.close()
        return redirect(url_for('form_supply_my_requests'))

    # GET — 폼 렌더
    bid = session.get('branch_id')
    # request_hidden=TRUE인 항목은 입고/출고/매트릭스에는 계속 노출하되 신청 화면에서만 숨김
    form_types = conn.execute(
        f'SELECT f.*, COALESCE(inv.quantity, -1) AS stock_qty '
        f'FROM form_types f '
        f'LEFT JOIN inventory inv ON inv.form_type_id = f.id AND inv.branch_id = {ph} '
        f'WHERE f.is_active AND NOT f.request_hidden ORDER BY f.sort_order',
        (bid,)
    ).fetchall()
    conn.close()
    return render_template('form_supply_request.html',
                           period=period_ctx,
                           form_types=form_types)


@app.route('/form-supply/my-requests')
@login_required
def form_supply_my_requests():
    """직원 — 내 신청 현황"""
    T = _get_T()
    role = session.get('role')
    bid  = session.get('branch_id')

    if role == 'admin':
        return redirect(url_for('form_supply_admin_requests'))
    if not bid:
        flash(T('flash.no_branch_short'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()
    reqs = conn.execute(
        'SELECT * FROM form_supply_requests WHERE branch_id=%s ORDER BY id DESC',
        (bid,)
    ).fetchall()

    result = []
    for r in reqs:
        items = conn.execute(
            'SELECT i.form_type_id, i.quantity, i.item_status, i.item_reject_reason, '
            'f.name AS form_name, f.unit, f.unit_detail '
            'FROM form_supply_request_items i '
            'JOIN form_types f ON f.id = i.form_type_id '
            'WHERE i.request_id=%s ORDER BY f.name',
            (r['id'],)
        ).fetchall()
        d = dict(r)
        d['items'] = [dict(x) for x in items]
        result.append(d)
    conn.close()
    return render_template('form_supply_my_requests.html', requests=result)


@app.route('/form-supply/requests/<int:req_id>/edit', methods=['GET', 'POST'])
@login_required
def form_supply_request_edit(req_id):
    """직원 — 대기 중 신청 수정"""
    T = _get_T()
    bid  = session.get('branch_id')
    role = session.get('role')
    if role == 'admin' or not bid:
        flash(T('flash.no_access'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    req = conn.execute(
        f'SELECT * FROM form_supply_requests WHERE id={ph} AND branch_id={ph}',
        (req_id, bid)
    ).fetchone()
    if not req:
        flash(T('flash.req_not_found'), 'danger')
        conn.close()
        return redirect(url_for('form_supply_my_requests'))
    if req['status'] != 'pending':
        flash(T('flash.pending_only_editable'), 'warning')
        conn.close()
        return redirect(url_for('form_supply_my_requests'))

    if request.method == 'POST':
        notes = request.form.get('notes', '').strip()
        items = []
        # 활성이고 '신청 숨김'이 아닌 양식만 받음 — 숨김 전에 열어둔 화면 등으로 보내도 서버에서 걸러냄
        for ft in conn.execute('SELECT id FROM form_types WHERE is_active AND NOT request_hidden').fetchall():
            fid = ft['id']
            raw = request.form.get(f'qty_{fid}', '').strip()
            if not raw:
                continue
            try:
                q = int(raw)
            except ValueError:
                continue
            if q >= 1:
                items.append((fid, min(q, 9999)))

        if not items:
            flash(T('flash.min_one_form'), 'danger')
            conn.close()
            return redirect(request.url)

        # 기존 항목 전부 교체
        conn.execute(f'DELETE FROM form_supply_request_items WHERE request_id={ph}', (req_id,))
        conn.execute(
            f'UPDATE form_supply_requests SET notes={ph}, updated_at={now_sql} WHERE id={ph}',
            (notes, req_id)
        )
        for fid, q in items:
            conn.execute(
                f'INSERT INTO form_supply_request_items (request_id, form_type_id, quantity) VALUES ({ph},{ph},{ph})',
                (req_id, fid, q)
            )
        conn.commit()
        log_action('운송양식_신청수정', f'#{req_id} {len(items)}종')
        flash(T('flash.form_req_updated').format(id=req_id), 'success')
        conn.close()
        return redirect(url_for('form_supply_my_requests'))

    # GET — 현재 항목 로드
    existing = conn.execute(
        f'SELECT form_type_id, quantity FROM form_supply_request_items WHERE request_id={ph}',
        (req_id,)
    ).fetchall()
    existing_qty = {row['form_type_id']: row['quantity'] for row in existing}

    # 신청 화면과 동일하게 '신청 숨김' 양식은 수정 화면에도 표시하지 않음
    form_types = conn.execute('SELECT * FROM form_types WHERE is_active AND NOT request_hidden '
                              'ORDER BY sort_order').fetchall()
    conn.close()
    return render_template('form_supply_request_edit.html',
                           req=dict(req),
                           form_types=form_types,
                           existing_qty=existing_qty)


@app.route('/admin/form-supply/requests')
@login_required
def form_supply_admin_requests():
    """관리자 — 전체 신청 목록"""
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()

    # lazy migration: item_status / item_reject_reason
    if USE_SQLITE:
        cols = [r[1] for r in conn.execute('PRAGMA table_info(form_supply_request_items)').fetchall()]
        if 'item_status' not in cols:
            conn.execute("ALTER TABLE form_supply_request_items ADD COLUMN item_status TEXT NOT NULL DEFAULT 'pending'")
        if 'item_reject_reason' not in cols:
            conn.execute("ALTER TABLE form_supply_request_items ADD COLUMN item_reject_reason TEXT NOT NULL DEFAULT ''")
        conn.commit()
    else:
        conn.execute("ALTER TABLE form_supply_request_items ADD COLUMN IF NOT EXISTS item_status TEXT NOT NULL DEFAULT 'pending'")
        conn.execute("ALTER TABLE form_supply_request_items ADD COLUMN IF NOT EXISTS item_reject_reason TEXT NOT NULL DEFAULT ''")
        conn.commit()

    reqs = conn.execute(
        'SELECT r.*, b.code AS branch_code, b.name AS branch_name '
        'FROM form_supply_requests r '
        'JOIN branches b ON b.id = r.branch_id '
        'ORDER BY r.id DESC'
    ).fetchall()

    result = []
    for r in reqs:
        items = conn.execute(
            'SELECT i.id AS item_id, i.form_type_id, i.quantity, '
            'i.item_status, i.item_reject_reason, '
            'f.name AS form_name, f.unit, f.unit_detail, '
            'COALESCE(inv.quantity, 0) AS stock_qty, '
            'COALESCE(inv.min_threshold, f.min_threshold, 2) AS stock_threshold, '
            'inv.last_updated AS stock_updated '
            'FROM form_supply_request_items i '
            'JOIN form_types f ON f.id = i.form_type_id '
            'LEFT JOIN inventory inv ON inv.branch_id = %s AND inv.form_type_id = i.form_type_id '
            'WHERE i.request_id=%s ORDER BY f.name',
            (r['branch_id'], r['id'],)
        ).fetchall()
        d = dict(r)
        d['items'] = [dict(x) for x in items]
        result.append(d)

    # 기간별 제목 목록 (중복 제거, 최신순)
    seen = set()
    period_titles = []
    for r in result:
        t = r.get('period_title') or ''
        if t and t not in seen:
            seen.add(t)
            period_titles.append(t)

    conn.close()
    return render_template('form_supply_admin_requests.html', requests=result, period_titles=period_titles)


@app.route('/admin/form-supply/requests/<int:req_id>/action', methods=['POST'])
@login_required
def form_supply_admin_action(req_id):
    """관리자 — 승인/반려 처리"""
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    action = request.form.get('action', '').strip()
    reject_reason  = request.form.get('reject_reason', '').strip()
    approve_reason = request.form.get('approve_reason', '').strip()

    if action not in ('approved', 'rejected'):
        flash(T('flash.invalid_request'), 'danger')
        return redirect(url_for('form_supply_admin_requests'))
    if action == 'rejected' and not reject_reason:
        flash(T('flash.reject_reason_required'), 'danger')
        return redirect(url_for('form_supply_admin_requests'))

    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    req = conn.execute(
        'SELECT r.*, b.name AS branch_name, b.email AS branch_email FROM form_supply_requests r '
        'JOIN branches b ON b.id = r.branch_id WHERE r.id=%s',
        (req_id,)
    ).fetchone()
    if not req:
        flash(T('flash.req_not_found'), 'danger')
        conn.close()
        return redirect(url_for('form_supply_admin_requests'))
    if req['status'] != 'pending':
        flash(T('flash.already_processed_req'), 'warning')
        conn.close()
        return redirect(url_for('form_supply_admin_requests'))

    conn.execute(
        f"UPDATE form_supply_requests "
        f"SET status={ph}, reject_reason={ph}, approve_reason={ph}, processed_by={ph}, processed_at={now_sql}, updated_at={now_sql} "
        f"WHERE id={ph}",
        (action,
         reject_reason if action == 'rejected' else '',
         approve_reason if action == 'approved' else '',
         session['username'], req_id)
    )
    # 항목별 item_status 일괄 동기화
    conn.execute(
        f"UPDATE form_supply_request_items SET item_status={ph} WHERE request_id={ph}",
        (action, req_id)
    )

    if action == 'approved':
        notif = f"[운송양식 신청 승인] 신청 #{req_id}가 승인되었습니다."
    else:
        notif = f"[운송양식 신청 반려] 신청 #{req_id}가 반려되었습니다. 사유: {reject_reason}"
    conn.execute(
        "INSERT INTO notifications (branch_id, message) VALUES (%s,%s)",
        (req['branch_id'], notif)
    )
    conn.commit()

    # ── 이메일 발송 ──────────────────────────────────────────────────
    branch_email = (req['branch_email'] or '').strip()
    if not branch_email:
        flash(f'처리 완료. 지점 이메일 미등록으로 안내 메일이 발송되지 않았습니다. (지점 이메일 관리에서 등록해 주세요)', 'warning')
    else:
        items = conn.execute(
            'SELECT i.quantity, ft.name AS form_name, ft.unit, ft.unit_detail '
            'FROM form_supply_request_items i '
            'JOIN form_types ft ON ft.id = i.form_type_id '
            'WHERE i.request_id=%s ORDER BY ft.sort_order',
            (req_id,)
        ).fetchall()

        if action == 'approved':
            mail_subject = f'[이스타항공] 운송양식 신청 #{req_id} 승인 안내'
        else:
            mail_subject = f'[이스타항공] 운송양식 신청 #{req_id} 반려 안내'

        item_lines = '\n'.join(
            f"  - {it['form_name']} / {it['unit'] or '—'} / {it['unit_detail'] or '—'} / {it['quantity']}개"
            for it in items
        )
        if action == 'approved':
            mail_body = (
                f"{req['branch_name']} 지점의 운송양식 신청 #{req_id}이 승인되었습니다.\n\n"
                + (f"전달사항: {approve_reason}\n\n" if approve_reason else '')
                + f"[신청 항목]\n{item_lines}\n\n"
                f"ZEGO에 로그인하여 내 신청 내역에서 확인해 주세요."
            )
        else:
            mail_body = (
                f"{req['branch_name']} 지점의 운송양식 신청 #{req_id}이 반려되었습니다.\n\n"
                f"반려 사유: {reject_reason}\n\n"
                f"[신청 항목]\n{item_lines}\n\n"
                f"ZEGO에 로그인하여 내 신청 내역에서 확인해 주세요."
            )
        mail_ok = send_mail([branch_email], mail_subject, mail_body)
        if not mail_ok:
            flash(f'처리는 완료되었으나 안내 메일 발송에 실패했습니다. (수신: {branch_email})', 'warning')
    # ─────────────────────────────────────────────────────────────────

    log_action(f'운송양식_{action}', f'#{req_id} {req["branch_name"]}')
    flash(T('flash.process_done').format(id=req_id, action=action), 'success')
    conn.close()
    return redirect(url_for('form_supply_admin_requests'))


@app.route('/admin/form-supply/requests/<int:req_id>/partial', methods=['POST'])
@login_required
def form_supply_partial_action(req_id):
    """관리자 — 항목별 부분 승인/반려"""
    T = _get_T()
    if session.get('role') != 'admin':
        return jsonify({'ok': False, 'error': T('flash.no_permission')}), 403

    data = request.get_json()
    if not data:
        return jsonify({'ok': False, 'error': T('flash.invalid_request')}), 400

    items_data    = data.get('items', [])
    approve_reason = data.get('approve_reason', '').strip()
    if not items_data:
        return jsonify({'ok': False, 'error': T('flash.no_item_data')}), 400

    conn = get_db()
    ph      = '%s' if not USE_SQLITE else '?'
    now_sql = 'NOW()' if not USE_SQLITE else "datetime('now')"

    req = conn.execute(
        f'SELECT r.*, b.name AS branch_name, b.email AS branch_email '
        f'FROM form_supply_requests r JOIN branches b ON b.id = r.branch_id '
        f'WHERE r.id={ph}', (req_id,)
    ).fetchone()
    if not req:
        conn.close(); return jsonify({'ok': False, 'error': T('flash.req_not_found')}), 404
    if req['status'] not in ('pending', 'partial'):
        conn.close(); return jsonify({'ok': False, 'error': T('flash.already_processed_req')}), 400

    for it in items_data:
        iid     = it.get('id')
        istatus = it.get('status', 'approved')
        ireason = it.get('reason', '').strip()
        if istatus not in ('approved', 'rejected') or not iid:
            continue
        conn.execute(
            f"UPDATE form_supply_request_items "
            f"SET item_status={ph}, item_reject_reason={ph} "
            f"WHERE id={ph} AND request_id={ph}",
            (istatus, ireason, iid, req_id)
        )

    all_statuses = [r['item_status'] for r in conn.execute(
        f'SELECT item_status FROM form_supply_request_items WHERE request_id={ph}', (req_id,)
    ).fetchall()]

    has_approved = any(s == 'approved' for s in all_statuses)
    has_rejected = any(s == 'rejected' for s in all_statuses)
    if all(s == 'approved' for s in all_statuses):
        new_status = 'approved'
    elif all(s == 'rejected' for s in all_statuses):
        new_status = 'rejected'
    elif has_approved or has_rejected:
        new_status = 'partial'
    else:
        new_status = 'pending'

    conn.execute(
        f"UPDATE form_supply_requests "
        f"SET status={ph}, approve_reason={ph}, processed_by={ph}, processed_at={now_sql}, updated_at={now_sql} "
        f"WHERE id={ph}",
        (new_status, approve_reason, session['username'], req_id)
    )

    approved_cnt = all_statuses.count('approved')
    rejected_cnt = all_statuses.count('rejected')
    if new_status == 'approved':
        notif = f"[운송양식 신청 승인] 신청 #{req_id}가 승인되었습니다."
    elif new_status == 'rejected':
        notif = f"[운송양식 신청 반려] 신청 #{req_id}가 반려되었습니다."
    else:
        notif = (f"[운송양식 부분승인] 신청 #{req_id} — "
                 f"승인 {approved_cnt}종 / 반려 {rejected_cnt}종")
    conn.execute(
        f"INSERT INTO notifications (branch_id, message) VALUES ({ph},{ph})",
        (req['branch_id'], notif)
    )
    conn.commit()

    branch_email = (req['branch_email'] or '').strip()
    if branch_email:
        approved_items = conn.execute(
            f"SELECT i.quantity, ft.name AS form_name "
            f"FROM form_supply_request_items i "
            f"JOIN form_types ft ON ft.id = i.form_type_id "
            f"WHERE i.request_id={ph} AND i.item_status='approved' ORDER BY ft.sort_order",
            (req_id,)
        ).fetchall()
        rejected_items = conn.execute(
            f"SELECT i.quantity, i.item_reject_reason, ft.name AS form_name "
            f"FROM form_supply_request_items i "
            f"JOIN form_types ft ON ft.id = i.form_type_id "
            f"WHERE i.request_id={ph} AND i.item_status='rejected' ORDER BY ft.sort_order",
            (req_id,)
        ).fetchall()

        subj_map = {'approved': '승인', 'rejected': '반려', 'partial': '부분승인'}
        mail_subject = f"[이스타항공] 운송양식 신청 #{req_id} {subj_map[new_status]} 안내"
        lines = [f"{req['branch_name']} 지점 운송양식 신청 #{req_id} 처리 결과입니다.\n"]
        if approve_reason:
            lines.append(f"전달사항: {approve_reason}\n")
        if approved_items:
            lines.append("[✔ 승인 항목]")
            for it in approved_items:
                lines.append(f"  {it['form_name']} / {it['quantity']}개")
            lines.append("")
        if rejected_items:
            lines.append("[✘ 반려 항목]")
            for it in rejected_items:
                rsn = f" — {it['item_reject_reason']}" if it['item_reject_reason'] else ''
                lines.append(f"  {it['form_name']} / {it['quantity']}개{rsn}")
            lines.append("")
        lines.append("ZEGO에 로그인하여 내 신청 내역에서 확인해 주세요.")
        mail_ok = send_mail([branch_email], mail_subject, '\n'.join(lines))
        if not mail_ok:
            app.logger.warning(f'[부분승인] 메일 발송 실패: req_id={req_id}, to={branch_email}')

    log_action('운송양식_부분승인', f'#{req_id} → {new_status}')
    conn.close()
    return jsonify({'ok': True, 'status': new_status})


@app.route('/admin/form-supply/matrix')
@login_required
def form_supply_matrix():
    """관리자 — 전 지점 양식 신청 현황 매트릭스"""
    T = _get_T()
    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    conn = get_db()

    form_types = conn.execute(
        'SELECT id, name FROM form_types WHERE is_active ORDER BY sort_order'
    ).fetchall()

    branches_gimpo, branches_city, branches_incheon = _matrix_branch_groups(conn)

    rows = conn.execute(
        "SELECT i.form_type_id, r.branch_id, i.quantity, r.created_at, r.processed_at, r.status, r.period_title "
        "FROM form_supply_request_items i "
        "JOIN form_supply_requests r ON r.id = i.request_id "
        "WHERE (r.status = 'approved' OR (r.status = 'partial' AND i.item_status = 'approved')) "
        "ORDER BY r.created_at"
    ).fetchall()

    # 설정 이력 — period_title 없는 기존 건 소급 추론에 사용
    settings_hist = conn.execute(
        "SELECT title, period_start, period_end FROM form_supply_settings "
        "WHERE title IS NOT NULL AND title != '' ORDER BY period_start"
    ).fetchall()
    conn.close()

    settings_list = [dict(s) for s in settings_hist]

    def resolve_period(row):
        """period_title 없는 행은 신청일 기준으로 설정 기간 제목 소급 적용"""
        pt = (row['period_title'] or '').strip()
        if pt:
            return pt
        # 신청일은 UTC 로 저장 → 한국 시간 날짜로 비교
        date_str = dt_filter(row['created_at'], '%Y-%m-%d') if row['created_at'] else ''
        if not date_str:
            return ''
        # 신청일 → 안 맞으면 처리일(승인일) 순으로, 그 날짜가 들어가는 신청 기간에 넣음
        proc_str = dt_filter(row['processed_at'], '%Y-%m-%d') if row['processed_at'] else ''
        for d in (date_str, proc_str):
            if not d:
                continue
            for s in settings_list:
                ps = str(s['period_start'])[:10]
                pe = str(s['period_end'])[:10]
                if ps <= d <= pe and s['title']:
                    return s['title']
        return _get_T()('matrix.no_period')   # 어느 신청 기간에도 안 맞는 건도 빠지지 않게

    # 기간 제목 목록 (삽입 순서 유지, 중복 제거)
    seen_t: set = set()
    period_titles: list = []
    resolved_rows = []
    for row in rows:
        t = resolve_period(row)
        resolved_rows.append((row, t))
        if t and t not in seen_t:
            seen_t.add(t)
            period_titles.append(t)

    def build_pivot(filtered_pairs):
        p = {ft['id']: {} for ft in form_types}
        for row, _ in filtered_pairs:
            fid = row['form_type_id']
            bid = row['branch_id']
            if fid not in p:
                continue
            if bid not in p[fid]:
                p[fid][bid] = []
            raw = str(row['created_at'] or '')
            date_label = raw[5:10].replace('-', '.')
            p[fid][bid].append({'qty': row['quantity'], 'date': date_label, 'status': row['status']})
        return p

    pivot_all       = build_pivot(resolved_rows)
    pivot_by_title  = {
        t: build_pivot([(r, rt) for r, rt in resolved_rows if rt == t])
        for t in period_titles
    }

    return render_template('form_supply_matrix.html',
                           form_types=form_types,
                           branches_gimpo=branches_gimpo,
                           branches_city=branches_city,
                           branches_incheon=branches_incheon,
                           pivot_all=pivot_all,
                           pivot_by_title=pivot_by_title,
                           period_titles=period_titles)


@app.route('/admin/form-supply/matrix/export')
@login_required
def form_supply_matrix_export():
    """매트릭스 엑셀 다운로드"""
    T = _get_T()
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    if session.get('role') != 'admin':
        flash(T('flash.admin_only'), 'danger')
        return redirect(url_for('dashboard'))

    period_param = request.args.get('period', 'ALL').strip()

    conn = get_db()
    ph = '%s' if not USE_SQLITE else '?'

    form_types = conn.execute(
        'SELECT id, name FROM form_types WHERE is_active ORDER BY sort_order'
    ).fetchall()
    branches_gimpo, branches_city, branches_incheon = _matrix_branch_groups(conn)
    rows = conn.execute(
        "SELECT i.form_type_id, r.branch_id, i.quantity, r.created_at, r.processed_at, r.status, r.period_title "
        "FROM form_supply_request_items i "
        "JOIN form_supply_requests r ON r.id = i.request_id "
        "WHERE (r.status = 'approved' OR (r.status = 'partial' AND i.item_status = 'approved')) "
        "ORDER BY r.created_at"
    ).fetchall()
    settings_hist = conn.execute(
        "SELECT title, period_start, period_end FROM form_supply_settings "
        "WHERE title IS NOT NULL AND title != '' ORDER BY period_start"
    ).fetchall()
    conn.close()

    settings_list = [dict(s) for s in settings_hist]

    def resolve_period(row):
        pt = (row['period_title'] or '').strip()
        if pt:
            return pt
        # 신청일은 UTC 로 저장 → 한국 시간 날짜로 비교
        date_str = dt_filter(row['created_at'], '%Y-%m-%d') if row['created_at'] else ''
        if not date_str:
            return ''
        # 신청일 → 안 맞으면 처리일(승인일) 순으로, 그 날짜가 들어가는 신청 기간에 넣음
        proc_str = dt_filter(row['processed_at'], '%Y-%m-%d') if row['processed_at'] else ''
        for d in (date_str, proc_str):
            if not d:
                continue
            for s in settings_list:
                ps = str(s['period_start'])[:10]
                pe = str(s['period_end'])[:10]
                if ps <= d <= pe and s['title']:
                    return s['title']
        return _get_T()('matrix.no_period')   # 어느 신청 기간에도 안 맞는 건도 빠지지 않게

    seen_t: set = set()
    period_titles: list = []
    resolved_rows = []
    for row in rows:
        t = resolve_period(row)
        resolved_rows.append((row, t))
        if t and t not in seen_t:
            seen_t.add(t)
            period_titles.append(t)

    def build_pivot(filtered_pairs):
        p = {ft['id']: {} for ft in form_types}
        for row, _ in filtered_pairs:
            fid = row['form_type_id']
            bid = row['branch_id']
            if fid not in p:
                continue
            if bid not in p[fid]:
                p[fid][bid] = 0
            p[fid][bid] += row['quantity']
        return p

    if period_param == 'ALL':
        pivot = build_pivot(resolved_rows)
        export_periods = period_titles
    else:
        pivot = build_pivot([(r, rt) for r, rt in resolved_rows if rt == period_param])
        export_periods = [period_param] if period_param in period_titles else []

    # ── 스타일 정의 ──────────────────────────────────────────────
    def _fill(hex_color):
        return PatternFill('solid', fgColor=hex_color.lstrip('#'))

    def _font(bold=False, color='000000', size=9):
        return Font(bold=bold, color=color, size=size)

    def _center():
        return Alignment(horizontal='center', vertical='center', wrap_text=True)

    def _left():
        return Alignment(horizontal='left', vertical='center', wrap_text=True)

    thin = Side(style='thin', color='D1D5DB')
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

    NAVY  = '1E293B'; WHITE = 'FFFFFF'
    GRAY  = 'F8FAFC'; GRAY2 = '334155'
    DIVBG = '1E293B'

    # ── 워크북 생성 ──────────────────────────────────────────────
    wb = Workbook()
    ws = wb.active
    sheet_title = period_param if period_param != 'ALL' else '전체 기간'
    ws.title = sheet_title[:31]

    groups = _matrix_excel_group_defs(branches_gimpo, branches_city, branches_incheon)

    # 열 너비
    total_data_cols = len(branches_gimpo) + 1 + len(branches_city) + 1 + len(branches_incheon) + 1
    ws.column_dimensions['A'].width = 30
    for col_idx in range(2, 2 + total_data_cols):
        ws.column_dimensions[get_column_letter(col_idx)].width = 9

    # ── 행 1: 그룹 헤더 (양식명 | 김포공항 | 도심공항 | 인천공항) ─────────────────
    ws.row_dimensions[1].height = 20
    cell = ws.cell(1, 1, '양식명')
    cell.fill = _fill(NAVY); cell.font = _font(True, WHITE, 9)
    cell.alignment = _center(); cell.border = border_thin

    # ── 행 2: 지점 코드 헤더 ────────────────────────────────────
    ws.row_dimensions[2].height = 18
    cell = ws.cell(2, 1, '')
    cell.fill = _fill(NAVY); cell.border = border_thin

    total_data_cols, col_info = _write_matrix_excel_headers(
        ws, groups, _fill, _font, _center, border_thin, GRAY2
    )

    # ── 데이터 행 ────────────────────────────────────────────────
    cur_row = 3

    def write_data_rows(ws_ref, pv, start_row):
        r = start_row
        for ft in form_types:
            ws_ref.row_dimensions[r].height = 15
            ft_data = pv.get(ft['id'], {})
            _write_matrix_excel_data_row(
                ws_ref, r, ft['name'], ft_data, col_info,
                _fill, _font, _center, _left, border_thin, GRAY
            )
            r += 1
        return r

    if period_param == 'ALL' and export_periods:
        for t in export_periods:
            # 기간 구분 행
            ws.row_dimensions[cur_row].height = 16
            ws.merge_cells(start_row=cur_row, start_column=1,
                           end_row=cur_row,   end_column=1 + total_data_cols)
            c = ws.cell(cur_row, 1, f'  {t}')
            c.fill = _fill(DIVBG); c.font = _font(True, WHITE, 9)
            c.alignment = _left(); c.border = border_thin
            cur_row += 1

            period_pairs = [(r, rt) for r, rt in resolved_rows if rt == t]
            period_pivot = build_pivot(period_pairs)
            cur_row = write_data_rows(ws, period_pivot, cur_row)
    elif period_param == 'ALL':
        cur_row = write_data_rows(ws, pivot, cur_row)
    else:
        # 단일 기간 — 기간 제목 한 줄
        if export_periods:
            ws.row_dimensions[cur_row].height = 16
            ws.merge_cells(start_row=cur_row, start_column=1,
                           end_row=cur_row,   end_column=1 + total_data_cols)
            c = ws.cell(cur_row, 1, f'  {export_periods[0]}')
            c.fill = _fill(DIVBG); c.font = _font(True, WHITE, 9)
            c.alignment = _left(); c.border = border_thin
            cur_row += 1
        cur_row = write_data_rows(ws, pivot, cur_row)

    # 1행 고정 (헤더 2행 고정)
    ws.freeze_panes = 'B3'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    from urllib.parse import quote
    safe_title = quote(f'양식신청현황_{sheet_title}.xlsx')
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'양식신청현황_{sheet_title}.xlsx'
    )



# ── TRS(무전기) 관리 ──────────────────────────────────────────────────────────

def _trs_clean(data):
    """요청 JSON → 저장용 dict (화이트리스트 필드만)."""
    out = {}
    for k in _TRS_FIELDS:
        if k not in data:
            continue
        v = data[k]
        if k == 'branch_id':
            out[k] = int(v) if str(v or '').strip().isdigit() else None
        elif k == 'can_call':
            out[k] = v in (True, 1, '1', 'true', 'Y')
        else:
            out[k] = str(v or '').strip()[:200]
    if 'status' in out and out['status'] not in TRS_STATUSES:
        out['status'] = '정상'
    return out


def _trs_diff(old, new, bnames):
    def show(k, v):
        if k == 'branch_id':
            return bnames.get(v, '-') if v else '-'
        if k == 'can_call':
            return '가능' if v else '불가'
        return v or '-'
    parts = []
    for k, v in new.items():
        ov = old.get(k)
        if k == 'can_call':
            ov, v = bool(ov), bool(v)
        if (ov or '') != (v or ''):
            parts.append(f"{_TRS_LABELS[k]}: {show(k, ov)} → {show(k, v)}")
    return ' / '.join(parts)


def _trs_can_view():
    """TRS 메뉴 열람: 관리자 또는 무전기가 1대 이상 등록된 지점 계정.
    결과는 10분간 세션에 캐시(새로 배정된 지점도 최대 10분 내 메뉴 노출)."""
    if session.get('role') == 'admin':
        return True
    bid = session.get('branch_id')
    if not bid:
        return False
    now_ts = _time.time()
    cached = session.get('_trs_view')
    if cached and cached[0] == bid and now_ts - cached[1] < 600:
        return cached[2]
    try:
        has = get_db().execute('SELECT 1 FROM trs_radios WHERE branch_id=%s LIMIT 1', (bid,)).fetchone()
    except Exception:
        return False  # 조회 실패 시 캐시하지 않고 이번 요청만 숨김
    session['_trs_view'] = [bid, now_ts, bool(has)]
    return bool(has)


def _trs_admin_only():
    if session.get('role') != 'admin':
        return jsonify(ok=False, error=_get_T()('trs.e_admin_only')), 403
    return None


def _trs_editor():
    """무전기 수정 권한 → (scope, denied).
    관리자: scope=None(전체). 지점 계정: scope=자기 branch_id(자기 지점 무전기만)."""
    if session.get('role') == 'admin':
        return None, None
    bid = session.get('branch_id')
    if not bid or not _trs_can_view():
        return None, (jsonify(ok=False, error=_get_T()('trs.e_no_perm')), 403)
    return int(bid), None


@app.route('/trs')
@login_required
def trs_page():
    if not _trs_can_view():
        flash(_get_T()('trs.flash_no_radios'), 'warning')
        return redirect(url_for('dashboard'))
    is_admin = session.get('role') == 'admin'
    conn = get_db()
    branches = [dict(r) for r in conn.execute(
        "SELECT id, code, name, type FROM branches WHERE type IN ('DOM','CARGO') "
        "ORDER BY CASE WHEN type='CARGO' THEN 1 ELSE 0 END, name"
    ).fetchall()]
    sql = ('SELECT id, radio_no, model, activated_on, branch_id, dept, holder, '
           'can_call, status, memo, updated_at, updated_by FROM trs_radios')
    params = ()
    if not is_admin:
        sql += ' WHERE branch_id=%s'
        params = (session.get('branch_id') or -1,)
    radios = []
    for r in conn.execute(sql, params).fetchall():
        d = dict(r)
        d['updated_at'] = dt_filter(d.get('updated_at')) if d.get('updated_at') else ''
        d['can_call'] = bool(d.get('can_call'))
        radios.append(d)
    history = []
    if is_admin:
        hsql, hparams = ('SELECT radio_no, action, detail, changed_by, changed_at FROM trs_history '
                         'ORDER BY id DESC LIMIT 300'), ()
    else:  # 지점: 우리 지점 무전기 이력 + 우리 지점 계정이 처리한 이력(삭제분 포함)
        hsql = ('SELECT radio_no, action, detail, changed_by, changed_at FROM trs_history '
                'WHERE branch_id=%s '
                'OR radio_id IN (SELECT id FROM trs_radios WHERE branch_id=%s) '
                'OR changed_by IN (SELECT username FROM users WHERE branch_id=%s) '
                'ORDER BY id DESC LIMIT 300')
        hparams = (session.get('branch_id') or -1,) * 3
    if hsql:
        for r in conn.execute(hsql, hparams).fetchall():
            d = dict(r)
            d['changed_at'] = dt_filter(d.get('changed_at')) if d.get('changed_at') else ''
            history.append(d)
    plan_st, plan = (None, [])
    try:
        plan_st, plan = _trs_plan_analysis(conn)
        if not is_admin:  # 지점 계정: 우리 지점 분석만 (기준 설정·스케줄 업로드는 관리자 전용)
            my_bid = session.get('branch_id')
            plan = [p for p in plan if p['branch_id'] == my_bid]
    except Exception as e:
        print(f'[trs_plan_analysis] {e}')
    conn.close()
    radios.sort(key=_trs_sort_key)
    return render_template('trs.html', radios=radios, branches=branches, history=history,
                           is_admin=is_admin, can_edit=True, my_branch=session.get('branch_id'),
                           depts=TRS_DEPTS, statuses=TRS_STATUSES,
                           models=TRS_MODELS, plan=plan, plan_st=plan_st,
                           plan_default_to=(datetime.now(_KST) + timedelta(days=6)).strftime('%Y-%m-%d'))


@app.route('/trs/save', methods=['POST'])
@login_required
def trs_save():
    scope, denied = _trs_editor()
    if denied:
        return denied
    data = request.get_json(silent=True) or {}
    rid  = data.get('id')
    if scope:
        data['branch_id'] = scope  # 지점 계정은 자기 지점으로만 등록·수정
    vals = _trs_clean(data)
    if not vals.get('radio_no'):
        return jsonify(ok=False, error=_get_T()('trs.e_radio_no')), 400
    if 'branch_id' in vals and not vals['branch_id']:
        return jsonify(ok=False, error=_get_T()('trs.need_branch')), 400
    user = session.get('username', '')
    conn = get_db()
    try:
        bnames = {r['id']: r['name'] for r in conn.execute('SELECT id, name FROM branches').fetchall()}
        dup = conn.execute('SELECT id FROM trs_radios WHERE radio_no=%s', (vals['radio_no'],)).fetchone()
        if dup and (not rid or int(dup['id']) != int(rid)):
            T = _get_T()
            return jsonify(ok=False, error=T('trs.e_dup').format(no=vals['radio_no'])
                                           + (T('trs.e_dup_branch') if scope else '')), 400
        if rid:
            old = conn.execute('SELECT * FROM trs_radios WHERE id=%s', (int(rid),)).fetchone()
            if not old or (scope and old['branch_id'] != scope):
                return jsonify(ok=False, error=_get_T()('trs.e_not_found')), 404
            detail = _trs_diff(dict(old), vals, bnames)
            if not detail:
                return jsonify(ok=True, unchanged=True)
            sets = ', '.join(f'{k}=%s' for k in vals)
            conn.execute(f'UPDATE trs_radios SET {sets}, updated_at=NOW(), updated_by=%s WHERE id=%s',
                         (*vals.values(), user, int(rid)))
            action = '수정'
        else:
            vals.setdefault('status', '정상')
            cols = ', '.join(vals)
            phs  = ', '.join(['%s'] * len(vals))
            conn.execute(f'INSERT INTO trs_radios ({cols}, updated_by) VALUES ({phs}, %s)',
                         (*vals.values(), user))
            rid = conn.execute('SELECT id FROM trs_radios WHERE radio_no=%s',
                               (vals['radio_no'],)).fetchone()['id']
            detail = _trs_diff({}, vals, bnames)
            action = '등록'
        conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by) '
                     'VALUES (%s,%s,%s,%s,%s)', (int(rid), vals['radio_no'], action, detail, user))
        conn.commit()
    except Exception as e:
        conn.rollback()
        return jsonify(ok=False, error=_get_T()('trs.e_save').format(e=e)), 500
    finally:
        conn.close()
    log_action(f'TRS_{action}', vals['radio_no'])
    return jsonify(ok=True)


@app.route('/trs/bulk', methods=['POST'])
@login_required
def trs_bulk():
    scope, denied = _trs_editor()
    if denied:
        return denied
    data = request.get_json(silent=True) or {}
    ids  = [int(i) for i in (data.get('ids') or []) if str(i).isdigit()]
    sets = _trs_clean(data.get('set') or {})
    sets.pop('radio_no', None)
    if scope:
        sets.pop('branch_id', None)  # 지점 계정은 다른 지점으로 이관 불가
    if 'branch_id' in sets and not sets['branch_id']:
        sets.pop('branch_id')
    if not ids or not sets:
        return jsonify(ok=False, error=_get_T()('trs.e_bulk_empty')), 400
    user = session.get('username', '')
    conn = get_db()
    changed = 0
    try:
        bnames = {r['id']: r['name'] for r in conn.execute('SELECT id, name FROM branches').fetchall()}
        for rid in ids:
            old = conn.execute('SELECT * FROM trs_radios WHERE id=%s', (rid,)).fetchone()
            if not old or (scope and old['branch_id'] != scope):
                continue
            old = dict(old)
            new = dict(sets)
            detail = _trs_diff(old, new, bnames)
            if not detail:
                continue
            cols = ', '.join(f'{k}=%s' for k in new)
            conn.execute(f'UPDATE trs_radios SET {cols}, updated_at=NOW(), updated_by=%s WHERE id=%s',
                         (*new.values(), user, rid))
            conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by) '
                         'VALUES (%s,%s,%s,%s,%s)', (rid, old['radio_no'], '일괄수정', detail, user))
            changed += 1
        conn.commit()
    except Exception as e:
        conn.rollback()
        return jsonify(ok=False, error=_get_T()('trs.e_save').format(e=e)), 500
    finally:
        conn.close()
    log_action('TRS_일괄수정', f'{changed}대')
    return jsonify(ok=True, changed=changed)


@app.route('/trs/<int:rid>/delete', methods=['POST'])
@login_required
def trs_delete(rid):
    scope, denied = _trs_editor()
    if denied:
        return denied
    user = session.get('username', '')
    conn = get_db()
    try:
        old = conn.execute('SELECT radio_no, model, branch_id FROM trs_radios WHERE id=%s', (rid,)).fetchone()
        if not old or (scope and old['branch_id'] != scope):
            return jsonify(ok=False, error=_get_T()('trs.e_not_found')), 404
        conn.execute('DELETE FROM trs_radios WHERE id=%s', (rid,))
        conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by, branch_id) '
                     'VALUES (%s,%s,%s,%s,%s,%s)',
                     (rid, old['radio_no'], '삭제', old['model'] or '-', user, old['branch_id']))
        conn.commit()
    finally:
        conn.close()
    log_action('TRS_삭제', old['radio_no'])
    return jsonify(ok=True)


@app.route('/trs/export')
@login_required
def trs_export():
    from openpyxl import Workbook
    from openpyxl.styles import Alignment
    if not _trs_can_view():
        return redirect(url_for('dashboard'))
    is_admin = session.get('role') == 'admin'
    conn = get_db()
    sql = ('SELECT t.*, b.name AS branch_name FROM trs_radios t '
           'LEFT JOIN branches b ON b.id = t.branch_id')
    params = ()
    if not is_admin:
        sql += ' WHERE t.branch_id=%s'
        params = (session.get('branch_id') or -1,)
    rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
    conn.close()
    rows.sort(key=lambda d: (d['branch_name'] or '', _trs_sort_key(d)))

    T = _get_T()
    wb = Workbook()
    ws = wb.active
    ws.title = T('trs.sheet_title')
    headers = [T(k) for k in ('trs.col_no', 'trs.col_branch', 'trs.col_radio_no', 'trs.col_model', 'trs.col_date',
                              'trs.col_dept', 'trs.col_holder', 'trs.callable', 'trs.col_status', 'trs.col_memo')]
    _apply_header(ws, headers, [6, 10, 10, 13, 12, 12, 22, 9, 9, 36])
    center = Alignment(horizontal='center', vertical='center')
    for i, d in enumerate(rows, 1):
        vals = [i, d['branch_name'] or '-', d['radio_no'], d['model'],
                d['activated_on'], T('trs.dept.' + (d['dept'] or '미지정')), d['holder'],
                'O' if d['can_call'] else 'X', T('trs.st.' + d['status']) if d['status'] else '', d['memo']]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i + 1, column=c, value=v)
            cell.border = _border()
            if c not in (7, 10):
                cell.alignment = center
    ws.freeze_panes = 'A2'
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    today = datetime.now(_KST).strftime('%Y%m%d')
    return send_file(buf, as_attachment=True, download_name=f"{T('trs.file_name')}_{today}.xlsx",
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ── TRS 적정 수량 분석 ───────────────────────────────────────────────────────

def _trs_num(v):
    return float(v) if '.' in str(v) else int(v)


_TRS_SHORT = {'총괄': '총괄', '여객조업사': '여객', '램프조업사': '램프'}
_TRS_SET_LABELS = {'win_pax_cntr_dom': ('여객 카운터 처리시간(국내선)', '분'),
                   'win_pax_cntr_intl': ('여객 카운터 처리시간(국제선)', '분'),
                   'win_pax_gate_dom': ('여객 게이트 처리시간(국내선)', '분'),
                   'win_pax_gate_intl': ('여객 게이트 처리시간(국제선)', '분'),
                   'win_ramp_dom': ('램프 게이트 처리시간(국내선)', '분'),
                   'win_ramp_intl': ('램프 게이트 처리시간(국제선)', '분'),
                   'spare_pct': ('예비율', '%'), 'ok_margin': ('여유 판정 기준', '대')}


def _trs_type_label(dept, per):
    # 항목 유형 표시: 0=고정, 1=동시 1편당(여객은 게이트), 2=여객 카운터 동시 1편당
    per = int(per or 0)
    if not per:
        return '고정'
    if dept == '여객조업사':
        return '카운터 동시 1편당' if per == 2 else '게이트 동시 1편당'
    return '동시 1편당'



def _trs_branch_criteria(conn, bid):
    """지점의 현재 기준 → (항목 리스트, 처리시간 등 설정값). 화면·분석과 같은 규칙."""
    st, ovr = _trs_plan_settings(conn)
    sb = {**st, **ovr.get(bid, {})}
    rows = [dict(r) for r in conn.execute(
        'SELECT dept, qty, memo, per_flight, note FROM trs_adjust WHERE branch_id=%s ORDER BY sort_order, id',
        (bid,)).fetchall()]
    for a in rows:
        a['per_flight'] = int(a.get('per_flight') or 0)
        a['note'] = a.get('note') or ''
    marked = conn.execute('SELECT 1 FROM trs_plan_settings WHERE k=%s',
                          (f'b{bid}:{TRS_ITEMS_MARKER}',)).fetchone()
    if not marked:
        rows = [{'dept': d, 'memo': n, 'qty': int(round(sb[k])), 'per_flight': per, 'note': ''}
                for d, n, per, k in TRS_DEFAULT_ITEMS] + rows
    return rows, {k: sb[k] for k in _TRS_SET_LABELS}


def _trs_criteria_diff(before, after):
    """기준 변경 전후 비교 → '추가: … / 삭제: … / 수정: … → …' 문자열."""
    def lbl(a, with_qty=True):
        t = f"{_TRS_SHORT.get(a['dept'], a['dept'])} {_trs_type_label(a['dept'], a['per_flight'])} {a['memo']}"
        if with_qty:
            t += f" {a['qty']}대"
        return t + (f" ({a['note']})" if a['note'] else '')
    key = lambda a: (a['dept'], a['memo'])
    sig = lambda a: (a['qty'], a['per_flight'], a['note'])
    (bi, bs), (ai, as_) = before, after
    parts, rest = [], list(bi)
    for a in ai:
        m = next((b for b in rest if key(b) == key(a)), None)
        if m is None:
            parts.append('추가: ' + lbl(a))
            continue
        rest.remove(m)
        if sig(m) != sig(a):
            parts.append(f'수정: {lbl(m)} → {lbl(a)}')
    parts += ['삭제: ' + lbl(b) for b in rest]
    for k, (name, unit) in _TRS_SET_LABELS.items():
        if float(bs[k]) != float(as_[k]):
            parts.append(f'{name}: {_trs_num_str(bs[k])}{unit} → {_trs_num_str(as_[k])}{unit}')
    return ' / '.join(parts)


def _trs_num_str(v):
    v = float(v)
    return str(int(v)) if v == int(v) else str(v)


def _trs_log_criteria(conn, bid, action, detail):
    bname = conn.execute('SELECT name FROM branches WHERE id=%s', (bid,)).fetchone()
    conn.execute('INSERT INTO trs_history (radio_id, radio_no, action, detail, changed_by, branch_id) '
                 'VALUES (%s,%s,%s,%s,%s,%s)',
                 (None, f"{bname['name'] if bname else bid} 기준", action, detail,
                  session.get('username', ''), bid))


def _trs_plan_settings(conn):
    """(공통 기준, {지점id: {항목: 값}}). 지점 값은 키 'b<지점id>:<항목>'으로 저장된 덮어쓰기."""
    st, ovr = dict(TRS_PLAN_DEFAULTS), {}
    legacy = {}     # 예전 단일 항목 '여객 고정(pax_fixed)' 값: {None(공통) 또는 지점id: 값}
    legacy_win = {}  # 예전 처리시간 3개 값: {(지점id|None, 예전키): 값}
    stored = set()  # 실제로 저장된 (지점id|None, 항목)
    try:
        for r in conn.execute('SELECT k, v FROM trs_plan_settings').fetchall():
            k = r['k']
            bid, key = None, k
            if k.startswith('b') and ':' in k:
                b, key = k[1:].split(':', 1)
                if not b.isdigit():
                    continue
                bid = int(b)
            try:
                val = _trs_num(r['v'])
            except ValueError:
                continue
            if key == 'pax_fixed':
                legacy[bid] = val
            elif key in _TRS_WIN_LEGACY:
                legacy_win[(bid, key)] = val
            elif key in TRS_PLAN_DEFAULTS:
                stored.add((bid, key))
                if bid is None:
                    st[key] = val
                else:
                    ovr.setdefault(bid, {})[key] = val
    except Exception:
        pass
    # 예전 '여객 고정' 합계는 새 항목으로 옮겨 해석: CNTR AGT = 합계 − CNTR MGR − GATE MGR
    # (새 항목 CNTR AGT를 이미 저장했으면 그 값을 우선)
    for bid in sorted(legacy, key=lambda b: b is not None):     # 공통 먼저
        if (bid, 'pax_cntr_agt') in stored:
            continue
        tgt = st if bid is None else ovr.setdefault(bid, {})
        base = st if bid is None else {**st, **tgt}
        tgt['pax_cntr_agt'] = max(legacy[bid] - base['pax_cntr_mgr'] - base['pax_gate_mgr'], 0)
    # 예전 '여객 처리시간(국내/국제)·램프 처리시간' → 카운터·게이트 / 국내·국제 로 나눈 새 항목에 같은 값
    for (bid, old), val in sorted(legacy_win.items(), key=lambda x: x[0][0] is not None):
        tgt = st if bid is None else ovr.setdefault(bid, {})
        for new in _TRS_WIN_LEGACY[old]:
            if (bid, new) not in stored:
                tgt[new] = val
    return st, ovr


def _hm(m):
    m %= 1440
    return f'{m // 60:02d}:{m % 60:02d}'


def _trs_peak(flights, win_of):
    """동시 처리 최대 편수. 각 편은 [STD-창, STD) 동안 처리 중으로 봄.
    반환: (피크 편수, 피크 시작, 피크 끝, 피크 시각 처리 중인 편명 목록)"""
    if not flights:
        return 0, '', '', []
    ivs = []
    for f in flights:
        h, m = map(int, f['std'].split(':'))
        end = h * 60 + m
        ivs.append((end - win_of(f), end, f))
    events = sorted([(s, 1) for s, _, _ in ivs] + [(e, -1) for _, e, _ in ivs],
                    key=lambda x: (x[0], x[1]))   # 같은 시각이면 종료(-1) 먼저
    cur = best = 0
    best_s = best_e = None
    for i, (t, d) in enumerate(events):
        cur += d
        if cur > best:
            best, best_s = cur, t
            best_e = next((t2 for t2, _ in events[i + 1:] if t2 > t), t)
    active = [f"ZE{f['flight_no']}" for s, e, f in ivs if s <= best_s < e]
    return best, _hm(best_s), _hm(best_e), active


def _trs_peak_multi(flights, comps):
    """comps = [(가중치, 창 함수)]. 시각 t 의 필요 = Σ 가중치 × (t 에 그 창 안에 있는 편수).
    이 값이 가장 큰 시각을 찾음(가중치가 모두 0이면 편수 합 기준).
    반환: (최대 필요, 시작, 끝, [구성별 동시 편수], [처리 중 편명])"""
    zero = (0, '', '', [0] * len(comps), [])
    if not flights:
        return zero
    ws = [w for w, _ in comps]
    pick = ws if any(ws) else [1] * len(comps)
    ivs = []
    for _, win in comps:
        lst = []
        for f in flights:
            h, m = map(int, f['std'].split(':'))
            e = h * 60 + m
            lst.append((e - win(f), e, f))
        ivs.append(lst)
    starts = sorted({s for lst in ivs for s, e, _ in lst if s < e})
    if not starts:
        return zero
    best = None
    for t in starts:
        cnt = [sum(1 for s, e, _ in lst if s <= t < e) for lst in ivs]
        v = sum(w * c for w, c in zip(pick, cnt))
        if best is None or v > best[0]:
            best = (v, t, cnt)
    _, t, cnt = best
    later = sorted({x for lst in ivs for s, e, _ in lst if s < e for x in (s, e) if x > t})
    active, seen = [], set()
    for lst in ivs:
        for s, e, f in lst:
            if s <= t < e and f['flight_no'] not in seen:
                seen.add(f['flight_no'])
                active.append(f"ZE{f['flight_no']}")
    return sum(w * c for w, c in zip(ws, cnt)), _hm(t), _hm(later[0] if later else t), cnt, active


def _trs_plan_analysis(conn):
    """지점별·날짜별로 필요 대수를 계산하고, 기간 중 가장 많이 필요한 날 기준으로 판정."""
    import math
    from collections import defaultdict
    st, ovr = _trs_plan_settings(conn)
    bnames = {r['id']: (r['name'], r['code']) for r in conn.execute('SELECT id, name, code FROM branches').fetchall()}
    have, unassigned, unusable = {}, {}, {}
    for r in conn.execute('SELECT branch_id, dept, status, COUNT(*) AS n FROM trs_radios '
                          'GROUP BY branch_id, dept, status').fetchall():
        bid = r['branch_id']
        if r['status'] not in ('정상', '예비'):
            unusable[bid] = unusable.get(bid, 0) + r['n']
        elif not r['dept']:
            unassigned[bid] = unassigned.get(bid, 0) + r['n']
        else:
            have.setdefault(bid, {})[r['dept']] = have.get(bid, {}).get(r['dept'], 0) + r['n']
    # sched[지점][국내0/국제1][날짜] = [편...]
    sched = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
    for r in conn.execute('SELECT branch_id, flight_no, dest, std, is_intl, basis_date FROM trs_sched '
                          'ORDER BY std').fetchall():
        sched[r['branch_id']][int(r['is_intl'])][r['basis_date']].append(dict(r))
    adjs = {}
    for r in conn.execute('SELECT id, branch_id, dept, qty, memo, per_flight, note, sort_order FROM trs_adjust '
                          'ORDER BY sort_order, id').fetchall():
        d = dict(r)
        d['per_flight'] = int(d.get('per_flight') or 0)
        d['note'] = d.get('note') or ''
        adjs.setdefault(r['branch_id'], []).append(d)
    # 기준 항목을 전부 행으로 관리하는 지점 (그 외 지점은 기본 구성 + 추가 행)
    item_branches = {int(r['k'][1:].split(':', 1)[0]) for r in conn.execute(
        'SELECT k FROM trs_plan_settings WHERE k LIKE %s', (f'b%:{TRS_ITEMS_MARKER}',)).fetchall()
        if r['k'][1:].split(':', 1)[0].isdigit()}

    wd = '월화수목금토일'
    T = _get_T()   # 계산 근거·피크 문구를 화면 언어로
    out = []
    order = ['GMP', 'TAE', 'PUS', 'ICN', 'CJU', 'CJJ']
    for bid in sorted(sched, key=lambda b: (order.index(bnames[b][1]) if bnames.get(b, ('', ''))[1] in order else 99)):
        if bnames.get(bid, ('', ''))[1] not in DOMESTIC_AIRPORTS:
            continue                         # 국내 공항 지점만 분석
        sb = {**st, **ovr.get(bid, {})}      # 지점별 기준 = 공통 + 지점 덮어쓰기
        spare = 1 + float(sb['spare_pct']) / 100
        margin = sb['ok_margin']
        groups = sched[bid]
        # 기준 항목: 고정 = 수량 × 1, 동시 1편당 = 수량 × 동시 처리 편수
        items = list(adjs.get(bid, []))
        if bid not in item_branches:
            items = [{'dept': dept, 'memo': name, 'qty': int(round(sb[key])), 'per_flight': per, 'note': ''}
                     for dept, name, per, key in TRS_DEFAULT_ITEMS] + items
        it_fix = lambda d: [(a['memo'], a['qty']) for a in items if a['dept'] == d and not a['per_flight'] and a['qty']]
        it_per = lambda d, kinds: [(a['memo'], a['qty']) for a in items
                                   if a['dept'] == d and int(a['per_flight'] or 0) in kinds and a['qty']]
        w_cntr = lambda f: sb['win_pax_cntr_intl'] if f['is_intl'] else sb['win_pax_cntr_dom']
        w_gate = lambda f: sb['win_pax_gate_intl'] if f['is_intl'] else sb['win_pax_gate_dom']
        w_ramp = lambda f: sb['win_ramp_intl'] if f['is_intl'] else sb['win_ramp_dom']
        w_any = lambda f: max(w_cntr(f), w_gate(f), w_ramp(f))   # 총괄: 누구든 처리 중인 편
        # 구분별 '동시 1편당' 구성: (표시 이름, 항목들, 창)
        comps_of = {
            '총괄': [('', it_per('총괄', (1, 2)), w_any)],
            '여객조업사': [(T('trs.cntr') + ' ', it_per('여객조업사', (2,)), w_cntr),
                         (T('trs.gate') + ' ', it_per('여객조업사', (1,)), w_gate)],
            '램프조업사': [('', it_per('램프조업사', (1, 2)), w_ramp)],
        }
        dates = sorted({d for g in groups.values() for d in g})

        def flights_on(d):
            fl = []
            for g in groups.values():
                if d in g:
                    fl += g[d]
                elif len(g) == 1:          # 하루치만 있는 구분(예: 국제선 1일 스케줄)은 매일 같다고 봄
                    fl += next(iter(g.values()))
            return sorted(fl, key=lambda f: f['std'])

        days = []
        for d in dates:
            fl = flights_on(d)
            needs, pks = {}, {}
            fmt = lambda xs: ' + '.join(f'{n} {q}' for n, q in xs)
            for dept, comps in comps_of.items():
                # 필요(t) = 고정 합 + Σ 구성별(항목 수량 합 × 그 시각 동시 편수) 가 가장 큰 시각 기준
                pk = _trs_peak_multi(fl, [(sum(q for _, q in its), win) for _, its, win in comps])
                pks[dept] = pk
                fixed = it_fix(dept)
                parts = [fmt(fixed)] if fixed else []
                for (label, its, _), n in zip(comps, pk[3]):
                    if its:
                        p_txt = fmt(its)
                        conc = label + T('trs.calc_conc').format(n=n)
                        parts.append(f'({p_txt}) × {conc}' if len(its) > 1 else f'{p_txt} × {conc}')
                formula = ' + '.join(parts) or T('trs.calc_none')
                if sb['spare_pct']:
                    formula += ' × ' + T('trs.calc_spare').format(p=_trs_num_str(sb['spare_pct']))
                total = sum(q for _, q in fixed) + pk[0]
                needs[dept] = (max(math.ceil(total * spare - 1e-9), 0), formula)
            pp, pr = pks['여객조업사'], pks['램프조업사']
            pk_pax = (T('trs.pk_pax').format(a=pp[3][0], b=pp[3][1]), pp[1], pp[2], pp[4])
            pk_ramp = (T('trs.n_flights').format(n=pr[3][0]), pr[1], pr[2], pr[4])
            try:
                wday = T('trs.wd.' + wd[datetime.strptime(d, '%Y-%m-%d').weekday()])
            except ValueError:
                wday = ''
            days.append({'date': d, 'wday': wday, 'flights': fl,
                         'n_dom': sum(1 for f in fl if not f['is_intl']), 'n_intl': sum(1 for f in fl if f['is_intl']),
                         'peak_pax': pk_pax, 'peak_ramp': pk_ramp, 'needs': needs,
                         'need_total': sum(n for n, _ in needs.values())})
        if not days:
            continue
        # 대표일 = 필요 대수 합계가 가장 큰 날 (같으면 편수 많은 날, 그다음 이른 날)
        rep = max(days, key=lambda x: (x['need_total'], len(x['flights']), -dates.index(x['date'])))
        rows = []
        for dept in ('총괄', '여객조업사', '램프조업사'):
            worst = max(days, key=lambda x: (x['needs'][dept][0], -dates.index(x['date'])))
            need, formula = worst['needs'][dept]
            h = have.get(bid, {}).get(dept, 0)
            diff = h - need
            rows.append({'dept': dept, 'have': h, 'need': need, 'diff': diff, 'formula': formula,
                         'date': worst['date'], 'wday': worst['wday'],
                         'verdict': '부족' if diff < 0 else ('여유' if diff > margin else '적정')})
        counts = [len(x['flights']) for x in days]
        tot_have = sum(r['have'] for r in rows)
        tot_need = sum(r['need'] for r in rows)
        out.append({
            'branch_id': bid, 'name': bnames.get(bid, ('?', ''))[0],
            'period': dates[0] if len(dates) == 1 else f'{dates[0]} ~ {dates[-1]}', 'n_days': len(dates),
            'n_min': min(counts), 'n_max': max(counts),
            'rep': rep, 'days': days, 'rows': rows,
            'tot_have': tot_have, 'tot_need': tot_need, 'tot_diff': tot_have - tot_need,
            'short': sum(-r['diff'] for r in rows if r['diff'] < 0),
            'other': have.get(bid, {}).get('기타', 0),
            'unassigned': unassigned.get(bid, 0), 'unusable': unusable.get(bid, 0),
            'items': items, 'st': sb, 'custom': bool(ovr.get(bid)) or bid in item_branches,
        })
    return st, out


_SCHED_LINE_RE = re.compile(
    r'ZE\s*(\d{2,4})\D{0,20}?\b([A-Z]{3})\s*(?:to|->|→|-)\s*([A-Z]{3})\b\s*'
    r'(?:(\d{1,2})\s*([A-Za-z]{3})\s+)?(\d{1,2}):(\d{2})')
_MONTHS = {m: i for i, m in enumerate(['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG',
                                       'SEP', 'OCT', 'NOV', 'DEC'], 1)}


def _parse_dcs_schedule(text):
    """DCS 출발편 화면을 복사한 텍스트 → {출발공항: [편...]}. 결항(Cancel) 줄은 제외."""
    out, skipped = {}, 0
    year = datetime.now(_KST).year
    for line in (text or '').splitlines():
        m = _SCHED_LINE_RE.search(line)
        if not m:
            continue
        if 'cancel' in line.lower():
            skipped += 1
            continue
        fno, org, dest, dd, mon, hh, mm = m.groups()
        basis = ''
        if dd and mon and mon.upper() in _MONTHS:
            basis = f'{year}-{_MONTHS[mon.upper()]:02d}-{int(dd):02d}'
        out.setdefault(org, []).append({'flight_no': fno, 'dest': dest,
                                        'std': f'{int(hh):02d}:{mm}', 'basis_date': basis,
                                        'is_intl': 0 if dest in DOMESTIC_AIRPORTS else 1})
    return out, skipped


@app.route('/trs/plan/settings', methods=['POST'])
@login_required
def trs_plan_settings_save():
    scope, denied = _trs_editor()
    if denied:
        return denied
    data = request.get_json(silent=True) or {}
    bid = data.get('branch_id')
    bid = int(bid) if str(bid or '').isdigit() else None
    values = data.get('values') or {}
    if not bid:
        return jsonify(ok=False, error=_get_T()('trs.need_branch')), 400
    if scope and bid != scope:  # 지점 계정은 자기 지점 기준만
        return jsonify(ok=False, error=_get_T()('trs.e_own_branch')), 403
    conn = get_db()
    try:
        # 같은 지점 기준 저장이 동시에 두 번 들어오면(더블클릭·재전송) '삭제 후 다시 넣기'가 겹쳐 목록이 두 배가 됨
        # → 지점별 잠금으로 한 번에 하나씩 처리 (트랜잭션 끝(commit/rollback)에 자동 해제)
        if not USE_SQLITE:
            conn.execute('SELECT pg_advisory_xact_lock(%s, %s)', (7307, bid))
        before = _trs_branch_criteria(conn, bid)
        if data.get('reset'):
            # 기준 항목·처리시간 등 이 지점의 기준 전체를 초기값(대구 TRS 배포안)으로
            conn.execute("DELETE FROM trs_plan_settings WHERE k LIKE %s", (f'b{bid}:%',))
            conn.execute('DELETE FROM trs_adjust WHERE branch_id=%s', (bid,))
            detail = _trs_criteria_diff(before, _trs_branch_criteria(conn, bid))
            _trs_log_criteria(conn, bid, '기준 초기화', detail or '변경 없음')
            conn.commit()
            log_action('TRS_적정수량_기준변경', f'지점 {bid} 초기값으로 되돌림')
            return jsonify(ok=True)
        common, _ = _trs_plan_settings(conn)
        clean = {}
        for k in TRS_PLAN_DEFAULTS:
            if k not in values:
                continue
            try:
                v = float(values[k])
            except (TypeError, ValueError):
                return jsonify(ok=False, error=_get_T()('trs.e_number')), 400
            if v < 0 or v > 1000:
                return jsonify(ok=False, error=_get_T()('trs.e_range')), 400
            clean[k] = int(v) if v == int(v) else v
        # 기준 항목 전체 (구분 + 유형 고정/동시 1편당 + 이름(필수) + 수량 + 비고) — 보낸 목록·순서로 통째로 교체
        items = None
        if isinstance(data.get('items'), list):
            items = []
            for a in data['items']:
                a = a or {}
                dept = a.get('dept')
                memo = str(a.get('memo') or '').strip()[:100]
                note = str(a.get('note') or '').strip()[:200]
                pf = a.get('per_flight')
                per_flight = 2 if pf in (2, '2') else (1 if pf in (True, 1, '1', 'true') else 0)
                if per_flight == 2 and dept != '여객조업사':
                    per_flight = 1   # 카운터/게이트 구분은 여객만
                try:
                    qty = int(a.get('qty'))
                except (TypeError, ValueError):
                    T = _get_T()
                    return jsonify(ok=False, error=T('trs.e_item_qty').format(memo=memo or T('trs.e_noname'))), 400
                if dept not in ('총괄', '여객조업사', '램프조업사') or not memo or abs(qty) > 999:
                    return jsonify(ok=False, error=_get_T()('trs.e_item_bad')), 400
                items.append((dept, qty, memo, per_flight, note))
        if items is not None:
            conn.execute('DELETE FROM trs_adjust WHERE branch_id=%s', (bid,))
            for i, (dept, qty, memo, per_flight, note) in enumerate(items):
                conn.execute('INSERT INTO trs_adjust (branch_id, dept, qty, memo, per_flight, note, sort_order) '
                             'VALUES (%s,%s,%s,%s,%s,%s,%s)', (bid, dept, qty, memo, per_flight, note, i))
            # 이 지점은 이제 기준 항목 전부를 행으로 관리
            conn.execute('DELETE FROM trs_plan_settings WHERE k=%s', (f'b{bid}:{TRS_ITEMS_MARKER}',))
            conn.execute('INSERT INTO trs_plan_settings (k, v) VALUES (%s,%s)', (f'b{bid}:{TRS_ITEMS_MARKER}', '1'))
        # 예전 단일 항목(여객 고정 합계)은 이 탭을 저장하면 새 항목 값으로 대체되므로 삭제
        conn.execute('DELETE FROM trs_plan_settings WHERE k=%s', (f'b{bid}:pax_fixed' if bid else 'pax_fixed',))
        if clean:  # 예전 처리시간 3개는 새 6개로 저장되므로 삭제
            for old in _TRS_WIN_LEGACY:
                conn.execute('DELETE FROM trs_plan_settings WHERE k=%s', (f'b{bid}:{old}' if bid else old,))
        for k, v in clean.items():
            key = f'b{bid}:{k}' if bid else k
            conn.execute('DELETE FROM trs_plan_settings WHERE k=%s', (key,))
            # 초기값과 같으면 따로 저장하지 않음 (저장 안 된 항목 = 초기값)
            if float(v) == float(common[k]):
                continue
            conn.execute('INSERT INTO trs_plan_settings (k, v) VALUES (%s,%s)', (key, str(v)))
        detail = _trs_criteria_diff(before, _trs_branch_criteria(conn, bid))
        if detail:
            _trs_log_criteria(conn, bid, '기준 변경', detail)
        conn.commit()
    finally:
        conn.close()
    log_action('TRS_적정수량_기준변경', f'지점 {bid}' if bid else '공통')
    return jsonify(ok=True)


def _read_sheet_rows(filename, data):
    """.xlsx/.xlsm/.csv → 시트별 행(셀 값 리스트)의 리스트."""
    ext = filename.rsplit('.', 1)[-1].lower() if '.' in filename else ''
    if len(data) > 5 * 1024 * 1024:
        raise ValueError('trs.e_file_big')
    if ext == 'xls':
        raise ValueError('trs.e_xls')
    if ext == 'csv':
        import csv
        for enc in ('utf-8-sig', 'cp949'):
            try:
                return [list(csv.reader(data.decode(enc).splitlines()))]
            except UnicodeDecodeError:
                continue
        raise ValueError('trs.e_csv_enc')
    if ext not in ('xlsx', 'xlsm'):
        raise ValueError('trs.e_file_type')
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    # 양식의 '작성 예시' 시트는 읽지 않음 (그대로 올려도 예시 편이 반영되지 않도록)
    return [[list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets
            if '예시' not in (ws.title or '')]


def _cell_text(v):
    """셀 값 → 문자열 (시각/날짜 객체는 HH:MM / DDMon 으로)."""
    from datetime import time as _dtime, date as _date
    if v is None:
        return ''
    if isinstance(v, datetime):
        if v.hour or v.minute:
            return v.strftime('%H:%M')
        return v.strftime('%d%b')
    if isinstance(v, _dtime):
        return v.strftime('%H:%M')
    if isinstance(v, _date):
        return v.strftime('%d%b')
    if isinstance(v, float) and 0 <= v < 1:   # 엑셀 시각 숫자 (하루의 비율)
        m = round(v * 1440)
        return f'{m // 60:02d}:{m % 60:02d}'
    return str(v).strip()


# ── 운항 시간표 엑셀 해석 엔진 ───────────────────────────────────────────────
# 열 이름이 아니라 '내용'으로 각 열의 역할을 판별한다 (편명·운항구간·운항기간·운항요일·출발시각·착/발 시각표).
# 열 이름은 비슷한 열끼리 구분할 때만 쓴다 (운항기간 vs 미운항기간, 출발 vs 도착).

_ROUTE_KO = {'김포': 'GMP', '제주': 'CJU', '청주': 'CJJ', '김해': 'PUS', '부산': 'PUS', '대구': 'TAE',
             '인천': 'ICN', '광주': 'KWJ', '여수': 'RSU', '울산': 'USN', '포항': 'KPO', '무안': 'MWX',
             '양양': 'YNY', '원주': 'WJU', '군산': 'KUV'}
_RANGE_RE = re.compile(r'(\d{2,4})[.\-/](\d{1,2})[.\-/](\d{1,2})\s*[~∼〜\-–]\s*(\d{2,4})[.\-/](\d{1,2})[.\-/](\d{1,2})')
_DATE_RE = re.compile(r'(?<!\d)(\d{4}|\d{2})[.\-/](\d{1,2})[.\-/](\d{1,2})(?!\d)')
_DMON_RE = re.compile(r'(?<!\d)(\d{1,2})\s*(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)(?![A-Z])', re.I)
_FLT_RE = re.compile(r'(?<![A-Z])ZE\s*-?\s*(\d{2,4})(?!\d)', re.I)
_FLT_NUM_RE = re.compile(r'^\s*\d{2,4}(\s*[/,]\s*\d{2,4})*\s*$')
_TIME_CELL_RE = re.compile(r'^\s*(\d{1,2}:\d{2}|\d{3,4})(\s*\+1)?(\s*[-~]\s*(\d{1,2}:\d{2}|\d{3,4})(\s*\+1)?)?\s*$')
_LEG_LINE_RE = re.compile(r'^\s*([A-Z]{3})\s*(\d{1,2}:\d{2}|\d{3,4})?\s*(\+1)?\s*/\s*(\d{1,2}:\d{2}|\d{3,4})?\s*(\+1)?\s*$')
_APT_RE = re.compile(r'(?<![A-Z0-9])([A-Z]{3})(?![A-Z0-9])')
_WEEKDAY_KO = '월화수목금토일'
_EXCL_WORDS = ('미운항', '운휴', '휴항', '비운항', 'exclude', 'non-op', 'not oper')
_DEP_WORDS = ('출발', 'dep', 'std', 'etd', '발')
_ARR_WORDS = ('도착', 'arr', 'sta', 'eta', '착')


def _to_date(y, m, d):
    from datetime import date as _date
    y = int(y)
    if y < 100:
        y += 2000
    try:
        return _date(y, int(m), int(d))
    except ValueError:
        return None


def _guess_year_date(day, mon):
    """'26Nov' 처럼 연도 없는 날짜 → 오늘에 가장 가까운 연도로."""
    today = datetime.now(_KST).date()
    m = _MONTHS[mon.upper()]
    y = today.year + (1 if m - today.month < -6 else -1 if m - today.month > 6 else 0)
    return _to_date(y, m, day)


def _date_ranges(v):
    """셀/줄 → [(시작, 끝)]. 기간 '2026.10.25~2027.03.27', 단일 날짜, '26Nov' 모두."""
    from datetime import date as _date
    if isinstance(v, datetime):
        return [(v.date(), v.date())]
    if isinstance(v, _date):
        return [(v, v)]
    text = str(v or '')
    out = []
    for m in _RANGE_RE.finditer(text):
        a, b = _to_date(*m.groups()[:3]), _to_date(*m.groups()[3:])
        if a and b:
            out.append((a, b))
    if out:
        return out
    for m in _DATE_RE.finditer(text):
        d = _to_date(*m.groups())
        if d:
            out.append((d, d))
    for m in _DMON_RE.finditer(text):
        d = _guess_year_date(*m.groups())
        if d:
            out.append((d, d))
    return out


def _weekdays(v):
    """'월화수목금토일' / '매일' / 'daily' / '1357' → {0..6} (월=0). 비어 있으면 None(=매일)."""
    t = str(v or '').strip()
    if not t:
        return None
    if '매일' in t or 'daily' in t.lower():
        return set(range(7))
    ko = {i for i, ch in enumerate(_WEEKDAY_KO) if ch in t}
    if ko:
        return ko
    num = {int(ch) - 1 for ch in t if ch in '1234567'}
    return num or None


def _tmin(t):
    """'0840' / '8:40' / 840 → 분. 잘못된 값이면 None."""
    t = str(t or '').strip()
    m = re.fullmatch(r'(\d{1,2}):(\d{2})', t) or re.fullmatch(r'(\d{1,2})(\d{2})', t)
    if not m or int(m.group(1)) > 23 or int(m.group(2)) > 59:
        return None
    return int(m.group(1)) * 60 + int(m.group(2))


def _hhmm(v):
    from datetime import time as _dtime
    if v is None or v == '':
        return None
    if isinstance(v, (datetime, _dtime)):
        return v.strftime('%H:%M')
    if isinstance(v, float) and 0 <= v < 1:
        m = round(v * 1440)
        return f'{m // 60:02d}:{m % 60:02d}'
    if isinstance(v, (int, float)):
        v = str(int(v))
    m = re.match(r'\s*(\d{1,2}:\d{2}|\d{3,4})', str(v))
    mins = _tmin(m.group(1)) if m else None
    return None if mins is None else _hm(mins)


def _route_codes(text):
    """'GMP-CJU' / 'ICN/NRT/ICN' / 'CJU to GMP' / '김포-제주' → 공항코드 목록(순서대로)."""
    t = str(text or '')
    codes = _APT_RE.findall(t.upper())
    if len(codes) >= 2:
        return codes
    hits = []
    for k, v in _ROUTE_KO.items():
        for m in re.finditer(k, t):
            hits.append((m.start(), v))
    return [v for _, v in sorted(hits)]


def _cell_kind(t):
    """셀 내용 하나의 종류."""
    t = (t or '').strip()
    if not t:
        return None
    lines = [l for l in t.splitlines() if l.strip()]
    if sum(1 for l in lines if _LEG_LINE_RE.match(l.upper())) >= 2:
        return 'leg'
    if _FLT_RE.search(t):
        return 'flt'
    if _RANGE_RE.search(t) or _DATE_RE.search(t) or _DMON_RE.fullmatch(t.strip()):
        return 'date'
    m = _TIME_CELL_RE.match(t)
    if m and _tmin(m.group(1)) is not None:
        return 'time'
    compact = re.sub(r'[\s,·/]', '', t)
    if compact in ('매일', 'daily', 'Daily', 'DAILY') or (compact and all(ch in _WEEKDAY_KO + '매일' for ch in compact)):
        return 'days'
    if len(_route_codes(t)) >= 2:
        return 'route'
    if _FLT_NUM_RE.match(t):
        return 'num'
    return 'other'


def _sheet_layout(texts):
    """시트 전체를 훑어 각 역할의 열 번호를 정함."""
    from collections import Counter
    ncol = max((len(r) for r in texts), default=0)
    kinds = [[_cell_kind(c) for c in r] for r in texts]
    data_rows = [i for i, ks in enumerate(kinds)
                 if ('flt' in ks or 'num' in ks) and any(k in ('time', 'leg', 'date', 'route') for k in ks)]
    if not data_rows:
        return None
    data_set = set(data_rows)
    header = [' '.join(texts[i][j].lower() for i in range(len(texts))
                       if i not in data_set and j < len(texts[i]))
              for j in range(ncol)]
    role_cols = {}
    for j in range(ncol):
        cnt = Counter(kinds[i][j] for i in data_rows if j < len(kinds[i]) and kinds[i][j])
        if not cnt:
            continue
        kind, n = cnt.most_common(1)[0]
        if n < max(1, 0.5 * sum(cnt.values())):
            continue
        if kind == 'num' and not any(w in header[j] for w in ('편명', 'flight', 'flt')):
            continue
        if kind == 'num':
            kind = 'flt'
        role_cols.setdefault(kind, []).append(j)
    lay = {}
    for role in ('flt', 'route', 'leg', 'days'):
        if role_cols.get(role):
            lay[role] = role_cols[role][0]
    for j in role_cols.get('date', []):
        if any(w in header[j] for w in _EXCL_WORDS):
            lay.setdefault('exclude', j)
        else:
            lay.setdefault('period', j)
    for j in role_cols.get('time', []):
        h = header[j]
        is_arr = any(w in h for w in _ARR_WORDS) and not any(w in h for w in _DEP_WORDS[:4])
        if not is_arr:
            lay.setdefault('std', j)
    if 'flt' not in lay or not ('leg' in lay or ('std' in lay and 'route' in lay)):
        return None
    return lay


def _parse_legs(cell):
    """'ICN /0840\\nNRT 1055/1150\\nICN 1445/' → [(출발, 도착, 출발분, 일차)]."""
    stops = []
    for l in str(cell or '').upper().splitlines():
        m = _LEG_LINE_RE.match(l)
        if m:
            stops.append(m.groups())
    legs, prev, off = [], None, 0
    for k, (apt, arr, arr_p1, dep, dep_p1) in enumerate(stops):
        for is_dep, t, p1 in ((False, arr, arr_p1), (True, dep, dep_p1)):
            mins = _tmin(t)
            if mins is None:
                continue
            if prev is not None and mins < prev:
                off += 1            # 자정을 넘김
            elif p1 and off == 0:
                off = 1             # '+1' 표기
            prev = mins
            if is_dep and k + 1 < len(stops):
                legs.append((apt, stops[k + 1][0], mins, off))
    return legs


def _extract_schedule(sheets):
    """시트들 → 운항 항목 목록. 항목: 출발·도착·편명·출발시각·일차·운항기간(요일 포함)·미운항기간."""
    entries, skipped = [], 0
    for rows in sheets:
        texts = [[_cell_text(c) for c in r] for r in rows]
        lay = _sheet_layout(texts)
        if not lay:
            # 열 구조를 못 찾으면 한 줄짜리 텍스트(DCS 화면 붙여넣기)로 해석
            p, s = _parse_dcs_schedule('\n'.join(' '.join(c for c in r if c) for r in texts))
            skipped += s
            for org, fl in p.items():
                for f in fl:
                    d = _date_ranges(f['basis_date'].replace('-', '.')) if f['basis_date'] else []
                    entries.append({'org': org, 'dest': f['dest'], 'fno': f['flight_no'], 'std': f['std'],
                                    'off': 0, 'windows': [(a, b, None) for a, b in d] or [(None, None, None)],
                                    'excludes': []})
            continue
        cell = lambda r, role: r[lay[role]] if role in lay and lay[role] < len(r) else ''
        cur_flts, cur_route = [], []
        for ri, r in enumerate(texts):
            ft = cell(r, 'flt')
            nums = _FLT_RE.findall(ft) or (re.findall(r'\d{2,4}', ft) if _FLT_NUM_RE.match(ft or '') else [])
            if nums:
                cur_flts = nums
            elif ft.strip():
                cur_flts = []      # 머리글·구분 행
                continue
            if not cur_flts:
                continue
            if not any(cell(r, k).strip() for k in ('std', 'leg', 'period', 'days')):
                continue
            rc = _route_codes(cell(r, 'route'))
            if len(rc) >= 2:
                cur_route = rc
            line = ' '.join(r).lower()
            if 'cancel' in line or '결항' in line:
                skipped += 1
                continue
            # 운항기간 줄과 운항요일 줄이 같은 수면 줄끼리 짝지음 (예: 기간 2줄 ↔ '매일 / 월수목토일')
            p_lines = [l for l in cell(r, 'period').splitlines() if _date_ranges(l)]
            d_lines = [l for l in cell(r, 'days').splitlines() if l.strip()]
            if p_lines and len(d_lines) == len(p_lines) and len(p_lines) > 1:
                windows = [(a, b, _weekdays(dl)) for pl, dl in zip(p_lines, d_lines) for a, b in _date_ranges(pl)]
            else:
                days = _weekdays(cell(r, 'days'))
                windows = [(a, b, days) for a, b in _date_ranges(cell(r, 'period'))] or [(None, None, days)]
            excludes = _date_ranges(cell(r, 'exclude'))
            # 구간(leg) 만들기
            legs = []
            raw_leg = rows[ri][lay['leg']] if 'leg' in lay and lay['leg'] < len(rows[ri]) else None
            if raw_leg:
                legs = _parse_legs(_cell_text(raw_leg))
            if not legs and 'std' in lay and len(cur_route) >= 2:
                std = _hhmm(rows[ri][lay['std']] if lay['std'] < len(rows[ri]) else None)
                if std:
                    h, m = map(int, std.split(':'))
                    legs = [(cur_route[0], cur_route[1], h * 60 + m, 0)]
            for k, (org, dest, mins, off) in enumerate(legs):
                fno = cur_flts[k] if k < len(cur_flts) else cur_flts[-1]
                entries.append({'org': org, 'dest': dest, 'fno': fno, 'std': _hm(mins), 'off': off,
                                'windows': windows, 'excludes': excludes})
    return entries, skipped


def _flights_on(entries, d):
    """특정 날짜에 출발하는 편 → {출발공항: [편...]}."""
    out, seen = {}, set()
    for e in entries:
        base = d - timedelta(days=e['off'])
        ok = any((a is None or a <= base <= b) and (wd is None or base.weekday() in wd)
                 for a, b, wd in e['windows'])
        if not ok or any(a <= base <= b for a, b in e['excludes']):
            continue
        key = (e['org'], e['fno'], e['std'])
        if key in seen:
            continue
        seen.add(key)
        out.setdefault(e['org'], []).append({'flight_no': e['fno'], 'dest': e['dest'], 'std': e['std'],
                                             'is_intl': 0 if e['dest'] in DOMESTIC_AIRPORTS else 1})
    return out


@app.route('/trs/plan/schedule', methods=['POST'])
@login_required
def trs_plan_schedule_save():
    denied = _trs_admin_only()
    if denied:
        return denied
    # 파일 업로드(multipart)는 전역 오류 핸들러가 HTML을 돌려줘 화면에 '서버 오류 (500)'만 보이므로,
    # 여기서 직접 잡아 실제 원인을 JSON으로 알려준다 (관리자 전용 기능).
    try:
        return _trs_plan_schedule_save_inner()
    except Exception as e:
        import traceback
        print(f'[trs_plan_schedule_save] {traceback.format_exc()}')
        try:
            get_db().rollback()
        except Exception:
            pass
        return jsonify(ok=False, error=_get_T()('trs.e_process').format(e=f'{type(e).__name__}: {e}')), 500


def _trs_plan_schedule_save_inner():
    T = _get_T()
    f = request.files.get('file')
    if not f or not f.filename:
        return jsonify(ok=False, error=T('trs.e_pick_file')), 400
    today = datetime.now(_KST).date()
    try:
        d_from = datetime.strptime(request.form.get('date_from', ''), '%Y-%m-%d').date()
    except ValueError:
        d_from = today
    try:
        d_to = datetime.strptime(request.form.get('date_to', ''), '%Y-%m-%d').date()
    except ValueError:
        d_to = d_from
    if d_to < d_from:
        return jsonify(ok=False, error=T('trs.e_bad_range')), 400
    n_days = (d_to - d_from).days + 1
    if n_days > 93:
        return jsonify(ok=False, error=T('trs.e_93')), 400
    try:
        rows = _read_sheet_rows(f.filename, f.read())
    except ValueError as e:
        return jsonify(ok=False, error=T(str(e))), 400
    except Exception:
        return jsonify(ok=False, error=T('trs.e_read')), 400
    entries, skipped = _extract_schedule(rows)
    if not entries:
        return jsonify(ok=False, error=T('trs.e_no_flights')), 400

    # 날짜별 운항편: {(출발공항, 국내0/국제1): {날짜: [편...]}}
    per_day = {}
    for i in range(n_days):
        d = d_from + timedelta(days=i)
        for org, flights in _flights_on(entries, d).items():
            for x in flights:
                per_day.setdefault((org, x['is_intl']), {}).setdefault(d.strftime('%Y-%m-%d'), []).append(x)
    conn = get_db()
    saved, unknown = {}, []
    try:
        bmap = {r['code']: (r['id'], r['name']) for r in conn.execute('SELECT id, code, name FROM branches').fetchall()}
        for (org, intl), by_date in per_day.items():
            if org not in DOMESTIC_AIRPORTS:
                continue                     # 해외 공항 출발편(복편)은 TRS 대상이 아님 — 조용히 무시
            if org not in bmap:
                if org not in unknown:
                    unknown.append(org)
                continue
            bid, bname = bmap[org]
            # 국내선/국제선을 따로 교체 — 국내선 시간표만 올려도 국제선 스케줄은 유지
            conn.execute('DELETE FROM trs_sched WHERE branch_id=%s AND is_intl=%s', (bid, intl))
            # 여러 행을 한 번에 INSERT (운영 DB는 행마다 네트워크 왕복이라 한 줄씩 넣으면 수백 번 왕복 → 시간 초과)
            vals = [(bid, x['flight_no'], x['dest'], x['std'], intl, date_s)
                    for date_s, grp in by_date.items() for x in grp]
            for i in range(0, len(vals), 150):      # SQLite 변수 999개 제한 대비 150행씩
                chunk = vals[i:i + 150]
                conn.execute('INSERT INTO trs_sched (branch_id, flight_no, dest, std, is_intl, basis_date) VALUES '
                             + ','.join(['(%s,%s,%s,%s,%s,%s)'] * len(chunk)),
                             tuple(v for row in chunk for v in row))
            counts = [len(g) for g in by_date.values()]
            lo, hi = min(counts), max(counts)
            saved[f"{bname} {T('trs.intl') if intl else T('trs.dom')}"] = \
                T('trs.n_flights').format(n=lo if lo == hi else f'{lo}~{hi}')
        conn.commit()
    finally:
        conn.close()
    if not saved:
        return jsonify(ok=False, error=T('trs.e_no_dep').format(f=d_from, t=d_to)), 400
    log_action('TRS_스케줄반영', f'{d_from}~{d_to} ' + ', '.join(f'{k} {v}' for k, v in saved.items()))
    return jsonify(ok=True, saved=saved, skipped=skipped, unknown=unknown, timetable=True,
                   date_from=d_from.strftime('%Y-%m-%d'), date_to=d_to.strftime('%Y-%m-%d'))


if __name__ == '__main__':
    pass
    _port = int(os.environ.get('PORT', '5000'))
    _host = os.environ.get('FLASK_RUN_HOST', '127.0.0.1')
    print(f'\n  로컬에서 브라우저 주소창에 입력: http://127.0.0.1:{_port}/\n'
          f'  (Windows에서 5000번이 안 열리면 설정 → AirPlay 수신 끄기, 또는 PORT=5001 로 실행)\n')
    app.run(debug=True, host=_host, port=_port)
