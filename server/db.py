# -*- coding: utf-8 -*-
"""사용 기록(용접조건) 저장소 - MariaDB.

GUI 앱이 실행될 때마다(정확일치로 찾았든, ML로 추론했든) 그 결과를 여기 한 줄씩
쌓는다. 이게 쌓여야 재학습할 데이터가 생긴다 - "가끔 수동으로 모으는 것"이 아니라
"실무에서 앱 쓸 때마다 자동으로 쌓이는 것"이 목적이므로, 쓰기 실패로 앱 실행
자체가 막히면 안 된다(로그 실패 != 조건표 생성 실패).

2026-09-01: SQLite 파일 하나에서 MariaDB로 옮겼다. 팀 여러 명이 같은 서버에
동시에 기록하는 구조라 파일 잠금 없이 동시 쓰기가 되는 쪽이 맞고, 백업·권한·
원격 조회도 DB 서버 기능을 그대로 쓸 수 있다.

호출 방식은 그대로 유지했다 - get_conn()이 돌려주는 객체가 conn.execute(sql, params)
/ commit() / close()를 그대로 받고, 플레이스홀더도 예전처럼 '?'를 쓴다(_Conn이
MariaDB의 '%s'로 바꿔준다). 그래서 reseed_all.py 같은 기존 스크립트가 import 한
줄만 바꾸면 그대로 돈다.

접속 정보: 같은 폴더의 db_config.json (git에 안 올라감).
          db_config.example.json을 복사해서 채우면 된다.
"""
from __future__ import annotations
import os
import json
import datetime

try:
    import pymysql
    from pymysql.cursors import DictCursor
except ImportError:  # pragma: no cover
    raise SystemExit(
        "PyMySQL이 없습니다. 아래 명령으로 설치하세요:\n"
        "    pip install PyMySQL\n"
        "(server/requirements.txt 에도 들어 있습니다)"
    )

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "db_config.json")
EXAMPLE_PATH = os.path.join(HERE, "db_config.example.json")

# 예전 SQLite 파일. 지금은 안 쓰고, migrate_sqlite_to_mariadb.py가 읽을 때만
# 참조한다. 지우지 말고 백업으로 남겨둘 것.
LEGACY_SQLITE_PATH = os.path.join(HERE, "usage.db")

_DEFAULTS = {"host": "127.0.0.1", "port": 3306, "user": "spot",
             "password": "", "database": "spot_welding", "charset": "utf8mb4"}


def load_config() -> dict:
    """db_config.json을 읽는다. 없으면 뭘 해야 하는지 알려주고 멈춘다."""
    if not os.path.exists(CONFIG_PATH):
        raise SystemExit(
            f"DB 접속 설정이 없습니다: {CONFIG_PATH}\n"
            f"  {os.path.basename(EXAMPLE_PATH)} 를 db_config.json 으로 복사한 뒤\n"
            f"  user / password / database 를 채우세요."
        )
    with open(CONFIG_PATH, encoding="utf-8") as f:
        cfg = json.load(f)
    out = dict(_DEFAULTS)
    out.update({k: v for k, v in cfg.items() if not k.startswith("_")})
    out["port"] = int(out["port"])
    return out


def describe_target() -> str:
    """지금 어느 DB를 보고 있는지 한 줄로. 비밀번호는 안 찍는다."""
    try:
        c = load_config()
    except SystemExit:
        return "(설정 없음)"
    return f"{c['user']}@{c['host']}:{c['port']}/{c['database']}"


# ── 스키마 ──────────────────────────────────────────────────────────
# MySQL 예약어와 겹치는 컬럼이 있어서(FORCE) 식별자를 전부 백틱으로 감쌌다.
# 문자 컬럼은 utf8mb4 - 재질명·차종명에 한글과 특수문자가 들어간다.
_SCHEMA = [
    """
    CREATE TABLE IF NOT EXISTS `records` (
        `id`          INT AUTO_INCREMENT PRIMARY KEY,
        `mat1` VARCHAR(120), `thk1` DOUBLE,
        `mat2` VARCHAR(120), `thk2` DOUBLE,
        `mat3` VARCHAR(120), `thk3` DOUBLE,
        `mat4` VARCHAR(120), `thk4` DOUBLE,
        `panel_count` INT    NOT NULL,
        `total_thk`   DOUBLE NOT NULL,
        `min_thk`     DOUBLE NOT NULL,
        -- 본통전(= 2통전). 아진 확인: 1통전=예열/가접, 2통전=본통전.
        -- 이름을 cur2/time2로 안 바꾸는 이유: ml.py/app.py/lookup.py가 이 이름을
        -- 쓰고 있어서, 학습 경로를 안 건드리고 저장만 늘리기 위함.
        `current` DOUBLE,
        `time_cy` DOUBLE,               -- 단위는 사이클(CY)로 통일해서 넣는다
        `force`   DOUBLE,               -- FORCE는 MySQL 예약어라 백틱 필수
        `squeeze` DOUBLE,               -- 가압력 도달시간 (아진: 디폴트 3CY)
        `cur1` DOUBLE, `time1` DOUBLE,  -- 1통전 (예열·가접)
        `cur3` DOUBLE, `time3` DOUBLE,  -- 3통전
        `cur4` DOUBLE, `time4` DOUBLE,  -- 4통전
        `pulse_count` INT,              -- 실제로 쓴 통전 수
        `hold_time`   DOUBLE,           -- 유지시간
        `turns_ratio` DOUBLE,           -- 권수비
        `source`     VARCHAR(20) NOT NULL,   -- '실측' | '예측확정' | '예측'
        `user_name`  VARCHAR(60),
        `drawing`    VARCHAR(160),
        `created_at` VARCHAR(32) NOT NULL,   -- ISO8601 문자열 (기존 형식 유지)
        KEY `idx_source` (`source`),
        KEY `idx_trainable` (`current`, `time_cy`)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
    """,
    """
    CREATE TABLE IF NOT EXISTS `spec_entries` (
        `id`          INT AUTO_INCREMENT PRIMARY KEY,
        `assy_no`     VARCHAR(60) NOT NULL,   -- 사양(ASSY) 품번
        `part_no`     VARCHAR(60) NOT NULL,   -- 부품 품번
        `qty`         INT NOT NULL,           -- 그 사양에 이 부품이 들어가는 개수
        `source_file` VARCHAR(255),
        `user_name`   VARCHAR(60),
        `status`      VARCHAR(20) NOT NULL DEFAULT '확정',  -- '확정' | '검토필요'
        `updated_at`  VARCHAR(32) NOT NULL,
        -- 같은 조합이 다시 들어오면 최신 값으로 덮어씀(누적)
        UNIQUE KEY `uq_spec` (`assy_no`, `part_no`),
        KEY `idx_spec_status` (`status`)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
    """,
    # 2026-09-01: 실무자가 웹으로 과거 조건표를 직접 올릴 수 있게 하면서 추가.
    # 같은 파일을 두 번 올려 데이터가 두 배가 되는 사고를 막는 게 주 목적이고,
    # 겸해서 "이 차종 데이터가 어느 파일에서 언제 누구를 통해 들어왔는지" 이력이 남는다.
    """
    CREATE TABLE IF NOT EXISTS `seeded_files` (
        `id`          INT AUTO_INCREMENT PRIMARY KEY,
        `filename`    VARCHAR(255) NOT NULL,   -- 올린 원본 파일명
        `sha256`      CHAR(64)     NOT NULL,   -- 내용 해시. 같으면 똑같은 파일이다
        `drawing`     VARCHAR(160) NOT NULL,   -- records.drawing 과 짝. 지울 때 이걸로 찾는다
        `n_rows`      INT          NOT NULL,   -- 이 파일에서 들어간 행 수
        `uploaded_by` VARCHAR(60),
        `uploaded_at` VARCHAR(32)  NOT NULL,
        `note`        VARCHAR(500),            -- 진단 요약(단위 판정, 제외 사유 등)
        UNIQUE KEY `uq_hash` (`sha256`),
        KEY `idx_drawing` (`drawing`)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
    """,
    # 2026-09-03: 서버 인증(팀원별 API 키) - SHA-256 해시 검증 방식.
    # 2026-09-07 도경님 결정으로 폐기: 키 발급/복사·붙여넣기가 실무자에게
    # 번거롭다는 이유로, 이미 다들 아는 사원번호를 그대로 받는 방식으로
    # 바꿨다(아래 employee_access). ⚠️ 사원번호는 비밀정보가 아니므로(명함
    # 등으로 쉽게 알 수 있음) 이 변경은 "같은 네트워크의 아무나 접근 차단"
    # 이라는 원래 인증 도입 목적을 더는 지키지 못한다 - 편의를 위해 그
    # 보안 수준을 낮추기로 명시적으로 합의된 트레이드오프다
    # (§대화 2026-09-07, claude/다펄스_필터_구현_20260903.md §6-5 참고).
    """
    CREATE TABLE IF NOT EXISTS `employee_access` (
        `id`            INT AUTO_INCREMENT PRIMARY KEY,
        `employee_no`   VARCHAR(60)  NOT NULL,   -- 사원번호 그대로(평문) 저장 - 비밀정보가 아니므로 해시 불필요
        `first_seen_at` VARCHAR(32)  NOT NULL,
        `last_used_at`  VARCHAR(32),
        UNIQUE KEY `uq_employee_no` (`employee_no`)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
    """,
]

# 나중에 컬럼이 더 늘면 여기에 (이름, 타입)으로 추가한다. init_db()가 없는 것만
# 골라서 ALTER TABLE 한다 - 여러 번 돌려도 안전(멱등).
_ADDED_COLUMNS = [
    ("squeeze", "DOUBLE"), ("cur1", "DOUBLE"), ("time1", "DOUBLE"),
    ("cur3", "DOUBLE"), ("time3", "DOUBLE"), ("cur4", "DOUBLE"), ("time4", "DOUBLE"),
    ("pulse_count", "INT"), ("hold_time", "DOUBLE"), ("turns_ratio", "DOUBLE"),
]

# 2026-09-02: spec_entries에도 나중에 붙인 컬럼이 생겼다(status). 이미 돌고
# 있는 DB에는 _SCHEMA의 CREATE TABLE IF NOT EXISTS가 안 먹으므로 여기서 붙인다.
_ADDED_SPEC_COLUMNS = [
    ("status", "VARCHAR(20) NOT NULL DEFAULT '확정'"),
]

# fetch_all_specs()가 돌려주는 상태. OCR로 읽은 사양표는 사람이 확인하기
# 전까지 여기 안 들어간다 - 아래 upsert_spec_entries 독스트링 참고.
USABLE_SPEC_STATUS = ("확정",)


def _to_mysql_placeholders(sql: str) -> str:
    """'?' 플레이스홀더를 MariaDB의 '%s'로 바꾼다. 따옴표 안의 '?'는 안 건드린다.

    기존 코드가 전부 '?'로 쓰여 있어서, 호출부를 다 고치는 대신 여기서 흡수한다.
    SQL 안에 리터럴 '%'가 있으면 pymysql이 포맷 문자로 착각하므로 '%%'로 이스케이프한다.
    """
    out = []
    quote = None
    for ch in sql:
        if quote:
            if ch == quote:
                quote = None
            out.append("%%" if ch == "%" else ch)
            continue
        if ch in ("'", '"', "`"):
            quote = ch
            out.append(ch)
        elif ch == "?":
            out.append("%s")
        elif ch == "%":
            out.append("%%")
        else:
            out.append(ch)
    return "".join(out)


class _Conn:
    """sqlite3.Connection처럼 쓰이던 호출부를 그대로 받기 위한 얇은 어댑터.

    - execute(sql, params) -> 커서 (fetchall/fetchone/rowcount/lastrowid 그대로)
    - 행은 dict로 나온다: r["assy_no"] 도 되고 dict(r) 도 된다
      (단, sqlite3.Row와 달리 r[0] 같은 위치 접근은 안 된다 - 호출부에서 이름을 쓸 것)
    """

    def __init__(self, raw):
        self._raw = raw

    def execute(self, sql, params=()):
        cur = self._raw.cursor()
        cur.execute(_to_mysql_placeholders(sql), params)
        return cur

    def executescript(self, statements):
        """sqlite3의 executescript 자리. 여러 문장을 순서대로 실행한다."""
        if isinstance(statements, str):
            statements = [s for s in statements.split(";") if s.strip()]
        for s in statements:
            if s.strip():
                self._raw.cursor().execute(s)

    def commit(self):
        self._raw.commit()

    def rollback(self):
        self._raw.rollback()

    def close(self):
        try:
            self._raw.close()
        except Exception:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        if exc[0] is None:
            self.commit()
        else:
            self.rollback()
        self.close()
        return False


def get_conn(database=None):
    """MariaDB 연결. database=False 를 주면 DB를 안 고르고 붙는다
    (CREATE DATABASE 하려면 그래야 한다)."""
    cfg = load_config()
    kw = dict(host=cfg["host"], port=cfg["port"], user=cfg["user"],
              password=cfg["password"], charset=cfg.get("charset", "utf8mb4"),
              cursorclass=DictCursor, autocommit=False)
    if database is not False:
        kw["database"] = database or cfg["database"]
    return _Conn(pymysql.connect(**kw))


def ensure_database():
    """설정에 적힌 데이터베이스가 없으면 만든다. 이미 있으면 아무것도 안 한다."""
    cfg = load_config()
    conn = get_conn(database=False)
    try:
        conn.execute(
            f"CREATE DATABASE IF NOT EXISTS `{cfg['database']}` "
            f"DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
        )
        conn.commit()
    finally:
        conn.close()


def _existing_columns(conn, table):
    rows = conn.execute(
        "SELECT COLUMN_NAME AS c FROM INFORMATION_SCHEMA.COLUMNS "
        "WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = ?", (table,)
    ).fetchall()
    return {r["c"] for r in rows}


def _migrate(conn):
    """없는 컬럼만 골라서 추가. 여러 번 돌려도 안전(멱등)."""
    added = []
    for table, cols in (("records", _ADDED_COLUMNS),
                        ("spec_entries", _ADDED_SPEC_COLUMNS)):
        have = _existing_columns(conn, table)
        if not have:      # 테이블 자체가 아직 없음 - _SCHEMA가 만들어준다
            continue
        for name, typ in cols:
            if name not in have:
                conn.execute(f"ALTER TABLE `{table}` ADD COLUMN `{name}` {typ}")
                added.append(f"{table}.{name}")
    return added


def init_db():
    """DB와 테이블을 만들고, 빠진 컬럼이 있으면 붙인다. 서버 기동 시 호출."""
    ensure_database()
    conn = get_conn()
    try:
        for stmt in _SCHEMA:
            conn.execute(stmt)
        added = _migrate(conn)
        if added:
            print(f"[db] 컬럼 추가: {', '.join(added)}")
        conn.commit()
    finally:
        conn.close()


def _normalize_panels(panels):
    """panels: [{"material": str, "thickness": float}, ...] (2~4장).
    순서 무관 물리량이므로 (재질,두께) 기준 정렬해 슬롯(mat1..mat4)에 고정 배정한다 -
    입력 순서가 달라도 같은 조합이면 같은 피처가 되게 하기 위함(안 그러면 학습이
    같은 조합을 다른 조합으로 착각한다)."""
    cleaned = [(str(p["material"]).strip(), round(float(p["thickness"]), 3))
               for p in panels if p.get("material") and p.get("thickness") is not None]
    cleaned.sort(key=lambda x: (x[0], x[1]))
    return cleaned


def insert_record(panels, current=None, time_cy=None, force=None,
                   source="실측", user_name=None, drawing=None,
                   squeeze=None, cur1=None, time1=None,
                   cur3=None, time3=None, cur4=None, time4=None,
                   pulse_count=None, hold_time=None, turns_ratio=None,
                   conn=None):
    """기록 하나 저장. panels는 2~4개 (재질,두께) 쌍. 반환: 저장된 행의 id.

    conn을 넘기면 그 연결을 재사용하고 커밋도 호출측이 한다 - 시딩처럼 수천 건을
    넣을 때 매 건 접속을 새로 여는 낭비를 막기 위함(SQLite 때는 파일이라 싼
    작업이었지만 DB 서버는 접속 자체가 비싸다)."""
    cleaned = _normalize_panels(panels)
    if len(cleaned) < 2:
        raise ValueError("판넬은 최소 2장 이상이어야 합니다.")
    if len(cleaned) > 4:
        raise ValueError("판넬은 최대 4장까지만 지원합니다.")

    slots = cleaned + [(None, None)] * (4 - len(cleaned))
    total_thk = round(sum(t for _m, t in cleaned), 3)
    min_thk = min(t for _m, t in cleaned)
    values = (
        slots[0][0], slots[0][1], slots[1][0], slots[1][1],
        slots[2][0], slots[2][1], slots[3][0], slots[3][1],
        len(cleaned), total_thk, min_thk, current, time_cy, force,
        squeeze, cur1, time1, cur3, time3, cur4, time4,
        pulse_count, hold_time, turns_ratio,
        source, user_name, drawing,
        datetime.datetime.utcnow().isoformat(timespec="seconds") + "Z",
    )
    sql = """INSERT INTO `records`
             (`mat1`,`thk1`,`mat2`,`thk2`,`mat3`,`thk3`,`mat4`,`thk4`,
              `panel_count`,`total_thk`,`min_thk`,`current`,`time_cy`,`force`,
              `squeeze`,`cur1`,`time1`,`cur3`,`time3`,`cur4`,`time4`,
              `pulse_count`,`hold_time`,`turns_ratio`,
              `source`,`user_name`,`drawing`,`created_at`)
             VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"""

    if conn is not None:                     # 호출측이 트랜잭션을 관리
        return conn.execute(sql, values).lastrowid

    own = get_conn()
    try:
        rid = own.execute(sql, values).lastrowid
        own.commit()
        return rid
    finally:
        own.close()


# 학습에 쓸 수 있는 출처. 사람이 확정한 값만이다.
TRAINABLE_SOURCES = ("실측",)


def fetch_trainable(min_rows=1):
    """학습용 기록. **source='실측'만** 돌려준다.

    2026-09-03: 다펄스(3통전/83ms x N) 필터를 여기서 뺐다. 통전 스케줄 필터는
    타깃마다 달라야 해서(전류·시간은 빼고 가압력은 쓴다) ml.train()으로 옮겼다.
    아래 SQL 주석 참고.

    ⚠️ 2026-09-01 수정. 전에는 source 무관하게 전부 돌려주고 ml.py에서 '예측'에
    낮은 가중치(0.2)를 줬는데, 그 설계 자체가 틀렸다:

      1. 조건표를 뽑으면 generate_report._log_usage()가 **모델이 뱉은 값**을
         source='예측'으로 기록한다.
      2. 실무자는 결과 엑셀을 받아서 자기 판단으로 값을 고친다(9.2 -> 8.5).
      3. 그런데 그 고친 값은 DB에 안 들어온다. DB엔 9.2가 그대로 남는다.
      4. confirm_records()는 source 글자만 '예측확정'으로 바꿀 뿐 값을 안 건드린다.
         -> 모델이 자기 추측을 "확정된 정답"으로 세탁하게 된다.

    가중치를 0.2로 낮춰도 방향이 틀린 데이터를 조금씩 먹이는 것이라 시간이
    지나면 편향이 누적된다. 그래서 아예 뺀다.

    새 학습 데이터는 **실무자가 값을 확정한 조건표를 웹으로 다시 올리는 경로**
    (upload_service)로만 들어온다. 그때 source='실측'으로 저장된다.
    결과 엑셀이 우리 템플릿 양식이라 그대로 다시 읽힌다(왕복 확인 완료).

    source='예측' 기록은 지우지 않고 남긴다 - 나중에 같은 도면의 확정본이
    올라오면 예측값과 대조해서 **현장 실제 적중률**을 잴 수 있다. 지금 우리가
    말하는 82%는 과거 조건표 기준이고, 실무자가 실제로 얼마나 고쳤는지가
    진짜 성능이다."""
    conn = get_conn()
    try:
        marks = ",".join(["?"] * len(TRAINABLE_SOURCES))
        # ⚠️ 다펄스(83ms x N) 필터는 여기서 하지 않는다 (2026-09-03 변경).
        #
        # 전에는 이 SQL이 `NOT (time_cy < 20 AND cur3 IS NOT NULL)`로 403행을
        # 뺐다. 그 필터엔 구멍이 두 개 있었다:
        #
        #   구멍 1 - cur3 칸이 빈 다펄스 파일을 못 잡는다.
        #       LX3 S_SILL 206행이 전부 SABC1470이고 time_cy의 85%가 83ms
        #       정수배인데 cur3은 0건이라 그대로 통과했다. 단일통전으로 학습돼
        #       그 차종 전류 정확도가 35.5%까지 떨어져 있었다.
        #   구멍 2 - 83x5, 83x6(236행)은 time_cy가 20 이상이라 통과했다.
        #
        # ms 기준으로 제대로 재면 403행이 아니라 1,358행(7개 차종)이다.
        # 그런데 그걸 여기서 한꺼번에 빼면 안 된다 - 가압력은 다펄스 행을
        # 계속 써야 더 정확하기 때문이다(통전 스케줄과 무관한 기계적 값).
        # 그래서 판별은 ml.is_pulsed()가 단일 출처로 갖고 있고, 적용은
        # ml.train()이 타깃별로 한다(ml.PULSE_EXCLUDED_TARGETS 참고).
        #
        # 즉 이 함수는 이제 "사람이 확정한 실측 행 전부"를 돌려준다.
        # 반환 행 수가 5,373이 아니라 5,776으로 늘어나는 게 정상이다.
        rows = conn.execute(
            f"SELECT * FROM `records` "
            f"WHERE `current` IS NOT NULL AND `time_cy` IS NOT NULL "
            f"AND `source` IN ({marks})", TRAINABLE_SOURCES
        ).fetchall()
        return [dict(r) for r in rows] if len(rows) >= min_rows else []
    finally:
        conn.close()


def fetch_unconfirmed(limit=50):
    """아직 사람이 확인 안 한 예측 기록을 최신순으로. 담당자가 이 목록을 보고
    맞는 걸 골라 confirm_records()로 승격시킨다 - 승격되면 다음 재학습부터
    '실측'과 같은 가중치(1.0)로 반영된다."""
    conn = get_conn()
    try:
        rows = conn.execute(
            "SELECT * FROM `records` "
            "WHERE `source` = '예측' AND `current` IS NOT NULL AND `time_cy` IS NOT NULL "
            "ORDER BY `id` DESC LIMIT ?", (int(limit),)
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def confirm_records(ids):
    """지정한 id들을 '예측확정'으로 표시한다(source='예측'인 것만).

    ⚠️ 2026-09-01 의미가 바뀌었다. 이제 이건 **학습에 아무 영향이 없다**
    (fetch_trainable이 '실측'만 가져간다 - 그 독스트링 참고).
    뜻은 "이 예측을 실무자가 고치지 않고 그대로 썼다"는 표시일 뿐이다.
    나중에 예측 대비 현장 적중률을 잴 때 쓰는 라벨이다.

    값을 고쳐서 쓰셨다면 이걸 누르면 안 된다 - 확정한 조건표를 웹 업로드
    화면에서 올리시면 그게 '실측'으로 학습에 들어간다."""
    if not ids:
        return []
    conn = get_conn()
    try:
        confirmed = []
        for rid in ids:
            cur = conn.execute(
                "UPDATE `records` SET `source` = '예측확정' "
                "WHERE `id` = ? AND `source` = '예측'", (rid,)
            )
            if cur.rowcount:
                confirmed.append(rid)
        conn.commit()
        return confirmed
    finally:
        conn.close()


def upsert_spec_entries(specs, source_file=None, user_name=None, status="확정"):
    """사양표 파싱 결과를 누적 저장한다. specs: {사양품번: {부품품번: 수량}}.
    같은 (사양,부품) 조합이 이미 있으면 최신 값으로 덮어쓴다 - 사양표가 개정될
    수 있으므로 마지막에 들어온 값을 신뢰한다. 반환: 저장/갱신을 시도한 행 수.

    status (2026-09-02 추가)
    -----------------------
    '확정'     사람이 만든 사양표(xlsx)에서 읽은 값. fetch_all_specs()가 쓴다.
    '검토필요'  OCR 등 기계가 읽은 값. 저장은 하되 fetch_all_specs()는 안 준다.

    왜 나눴나: 2026-08-31에 캡처 이미지 1장을 OCR 테스트한 결과 24건이
    lookup.py의 자동 업로드를 타고 공용 DB에 그대로 들어가 있었다. 내용도
    성한 게 아니었다 - 사양 하나짜리 표를 4개로 읽었고
    ('U110-EN000' / 'U10-ENOBO' / '2U2Z0-ENCCO' / 'M20-ENC6O'),
    부품도 0을 O·6으로 잘못 읽어 '71401-ENOGO', '71402-EN060'이 생겼다.
    그게 DB에 남아 있으면 사양표를 안 붙이고 돌린 실행이 fetch_all_specs()로
    그걸 집어와서, 있지도 않은 사양 4개로 판넬을 걸러낸다.
    records 쪽에서 '예측'을 학습에서 뺀 것(fetch_trainable 참고)과 같은 이유다 -
    사람이 확인하지 않은 값은 자동으로 흘러다니면 안 된다."""
    now = datetime.datetime.utcnow().isoformat(timespec="seconds") + "Z"
    conn = get_conn()
    try:
        n = 0
        for assy_no, parts in (specs or {}).items():
            if not assy_no or not parts:
                continue
            for part_no, qty in parts.items():
                if not part_no or qty is None:
                    continue
                conn.execute(
                    """INSERT INTO `spec_entries`
                           (`assy_no`,`part_no`,`qty`,`source_file`,`user_name`,
                            `status`,`updated_at`)
                       VALUES (?,?,?,?,?,?,?)
                       ON DUPLICATE KEY UPDATE
                           `qty` = VALUES(`qty`),
                           `source_file` = VALUES(`source_file`),
                           `user_name` = VALUES(`user_name`),
                           `status` = VALUES(`status`),
                           `updated_at` = VALUES(`updated_at`)""",
                    (str(assy_no).strip(), str(part_no).strip(), int(qty),
                     source_file, user_name, status, now),
                )
                n += 1
        conn.commit()
        return n
    finally:
        conn.close()


def fetch_all_specs():
    """누적된 사양표를 {사양품번: {부품품번: 수량}}으로 합쳐서 돌려준다.
    GUI가 이번 실행에 사양표를 안 붙였을 때 이 결과를 대신 쓴다.

    status='확정'인 것만 준다(USABLE_SPEC_STATUS). OCR로 읽은 '검토필요'는
    저장은 돼 있어도 여기로 안 나온다 - upsert_spec_entries 독스트링 참고."""
    marks = ",".join("?" * len(USABLE_SPEC_STATUS))
    conn = get_conn()
    try:
        rows = conn.execute(
            f"SELECT `assy_no`,`part_no`,`qty` FROM `spec_entries` "
            f"WHERE `status` IN ({marks})", USABLE_SPEC_STATUS).fetchall()
        out = {}
        for r in rows:
            out.setdefault(r["assy_no"], {})[r["part_no"]] = r["qty"]
        return out
    finally:
        conn.close()


def count_spec_entries():
    conn = get_conn()
    try:
        return conn.execute("SELECT COUNT(*) AS n FROM `spec_entries`").fetchone()["n"]
    finally:
        conn.close()


def count_records():
    conn = get_conn()
    try:
        return conn.execute("SELECT COUNT(*) AS n FROM `records`").fetchone()["n"]
    finally:
        conn.close()


def dump_backup(out_path=None):
    """records + spec_entries 전체를 JSON 한 파일로 떠서 저장한다.

    SQLite 때는 파일을 shutil.copy2로 복사하면 됐지만 DB 서버는 그럴 수 없다.
    mysqldump가 PATH에 없는 PC도 있어서, 외부 명령에 기대지 않고 파이썬으로
    뜬다. 재시딩·초기화처럼 되돌릴 수 없는 작업 직전에 부른다.
    반환: 저장한 파일 경로."""
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = out_path or os.path.join(HERE, f"backup_{ts}.json")
    conn = get_conn()
    try:
        data = {
            "dumped_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "target": describe_target(),
            "records": [dict(r) for r in conn.execute("SELECT * FROM `records`").fetchall()],
            "spec_entries": [dict(r) for r in conn.execute("SELECT * FROM `spec_entries`").fetchall()],
        }
    finally:
        conn.close()
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    print(f"[db] 백업 저장: {out_path} "
          f"(records {len(data['records'])}건, spec {len(data['spec_entries'])}건)")
    return out_path


# ── 조건표 파일 이력 (2026-09-01) ────────────────────────────────────

def find_seeded_by_hash(sha256):
    """같은 내용의 파일이 이미 올라갔는지. 있으면 그 행, 없으면 None."""
    conn = get_conn()
    try:
        return conn.execute(
            "SELECT * FROM `seeded_files` WHERE `sha256` = ?", (sha256,)).fetchone()
    finally:
        conn.close()


def find_seeded_by_drawing(drawing):
    """같은 차종 라벨로 이미 올라간 파일들. 개정본 판정에 쓴다."""
    conn = get_conn()
    try:
        return [dict(r) for r in conn.execute(
            "SELECT * FROM `seeded_files` WHERE `drawing` = ? ORDER BY `id`",
            (drawing,)).fetchall()]
    finally:
        conn.close()


def list_seeded_files():
    """올라간 조건표 전체 목록(최근 순). 실제 DB에 남아 있는 행 수도 같이 센다 -
    이력과 실제가 어긋나면(누가 손으로 지웠다든지) 바로 보이게 하려고."""
    conn = get_conn()
    try:
        rows = [dict(r) for r in conn.execute(
            "SELECT * FROM `seeded_files` ORDER BY `id` DESC").fetchall()]
        for r in rows:
            r["actual_rows"] = conn.execute(
                "SELECT COUNT(*) AS n FROM `records` WHERE `drawing` = ?",
                (r["drawing"],)).fetchone()["n"]
        return rows
    finally:
        conn.close()


def delete_seeded_file(file_id):
    """조건표 하나를 통째로 되돌린다 - 그 차종으로 들어간 실측 행과 이력을 같이 지운다.

    source='실측'만 지운다. 실사용 중 쌓인 '예측'/'예측확정'은 이 조건표에서 온 게
    아니므로 남긴다(같은 drawing 라벨이 붙어 있어도 출처가 다르다).
    반환: (지운 records 수, 파일명)."""
    conn = get_conn()
    try:
        row = conn.execute(
            "SELECT * FROM `seeded_files` WHERE `id` = ?", (file_id,)).fetchone()
        if not row:
            return (0, None)
        cur = conn.execute(
            "DELETE FROM `records` WHERE `drawing` = ? AND `source` = '실측'",
            (row["drawing"],))
        n = cur.rowcount
        conn.execute("DELETE FROM `seeded_files` WHERE `id` = ?", (file_id,))
        conn.commit()
        return (n, row["filename"])
    finally:
        conn.close()


def record_seeded_file(filename, sha256, drawing, n_rows,
                       uploaded_by=None, note=None, conn=None):
    """조건표 하나가 들어갔다는 이력을 남긴다."""
    now = datetime.datetime.utcnow().isoformat(timespec="seconds") + "Z"
    sql = """INSERT INTO `seeded_files`
                 (`filename`,`sha256`,`drawing`,`n_rows`,`uploaded_by`,`uploaded_at`,`note`)
             VALUES (?,?,?,?,?,?,?)"""
    vals = (filename, sha256, drawing, int(n_rows), uploaded_by, now,
            (note or "")[:500])
    if conn is not None:
        return conn.execute(sql, vals).lastrowid
    own = get_conn()
    try:
        rid = own.execute(sql, vals).lastrowid
        own.commit()
        return rid
    finally:
        own.close()


def delete_records_by_drawing(drawing, conn=None):
    """같은 차종의 기존 실측 행을 지운다(개정본으로 교체할 때). 반환: 지운 수."""
    sql = "DELETE FROM `records` WHERE `drawing` = ? AND `source` = '실측'"
    if conn is not None:
        return conn.execute(sql, (drawing,)).rowcount
    own = get_conn()
    try:
        n = own.execute(sql, (drawing,)).rowcount
        own.commit()
        return n
    finally:
        own.close()


# ── API 키 (2026-09-03, 서버 인증) ───────────────────────────────────
# 코드리뷰 지적사항 #1(인증 없음) 대응. 팀원별로 키를 하나씩 발급한다(공유 토큰
# 아님) - 발급/복사·붙여넣기가 번거롭다는 실무 피드백으로 2026-09-07 폐기.
#
# 도경님 결정: 편의성 우선, 보안 약화 감수(§대화 2026-09-07). 사원번호를
# 그대로 받아서 통과시킨다 - 검증(진짜 그 사람이 맞는지)이 아니라 식별
# (누가 썼는지 로그로 남기는 것) 목적으로 격하됐다는 점을 분명히 해둔다.
# ⚠️ 사원번호를 아는 사람이면 팀 외부인도 그대로 통과된다 - "같은 네트워크의
# 아무나 접근 차단"이라는 원래 목적은 이 방식으로는 지켜지지 않는다.


def record_employee_access(employee_no):
    """사원번호를 받아 통과 여부를 정한다. 반환: 통과시키면 True.

    비어 있으면 False(거부) - 그 외에는 어떤 사원번호든 무조건 통과시킨다.
    형식 검사도, 등록된 목록과의 대조도 하지 않는다(그런 목록을 만드는 순간
    다시 "누가 등록됐는지 관리"가 필요해져서 API 키 방식의 번거로움이
    되돌아온다 - 도경님이 피하고 싶어했던 지점).

    통과 여부와 별개로 employee_access 테이블에 사원번호와 최근 사용
    시각을 남긴다 - 순수 로깅 목적(나중에 누가 언제 썼는지 확인용)이지
    접근 차단에 쓰이지 않는다. 로깅이 실패해도(동시성 등) 통과 여부에는
    영향을 주지 않는다 - 요청마다 서버가 죽으면 안 된다."""
    if not employee_no or not str(employee_no).strip():
        return False
    employee_no = str(employee_no).strip()
    now = datetime.datetime.utcnow().isoformat(timespec="seconds") + "Z"
    try:
        conn = get_conn()
        try:
            row = conn.execute(
                "SELECT `id` FROM `employee_access` WHERE `employee_no` = ?",
                (employee_no,)).fetchone()
            if row:
                conn.execute("UPDATE `employee_access` SET `last_used_at` = ? WHERE `id` = ?",
                             (now, row["id"]))
            else:
                conn.execute(
                    "INSERT INTO `employee_access` (`employee_no`,`first_seen_at`,`last_used_at`) "
                    "VALUES (?,?,?)", (employee_no, now, now))
            conn.commit()
        finally:
            conn.close()
    except Exception:
        pass   # 로깅 실패해도 인증(통과) 자체는 막지 않는다
    return True


def list_employee_access():
    """지금까지 서버를 쓴 사원번호 목록(로그 조회용). 최근 사용순."""
    conn = get_conn()
    try:
        return [dict(r) for r in conn.execute(
            "SELECT `id`,`employee_no`,`first_seen_at`,`last_used_at` "
            "FROM `employee_access` ORDER BY `last_used_at` DESC").fetchall()]
    finally:
        conn.close()
