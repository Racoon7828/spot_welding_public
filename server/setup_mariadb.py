# -*- coding: utf-8 -*-
"""MariaDB 최초 설정 도우미. 2026-09-01.

*** 도경님 컴퓨터에서 직접 실행 ***  (MariaDB가 그 PC에 있으므로)

    cd spot_welding_v3\\server
    pip install -r requirements.txt
    python setup_mariadb.py

하는 일 (root 비밀번호를 한 번만 물어본다):
  1) MariaDB에 root로 붙어서 버전·포트를 확인한다
  2) 데이터베이스(spot_welding)를 utf8mb4로 만든다
  3) 앱 전용 계정(spot@localhost)을 만들고 그 DB 권한만 준다
  4) db_config.json 을 써준다 (git에는 안 올라간다)
  5) 앱 계정으로 다시 붙어서 테이블까지 만들어 본다

이미 있는 것은 건너뛴다 - 여러 번 돌려도 안전하다.
기존 데이터는 지우지 않는다 (이 스크립트는 DROP을 하지 않는다).
"""
from __future__ import annotations
import getpass
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

try:
    import pymysql
    from pymysql.cursors import DictCursor
except ImportError:
    raise SystemExit("PyMySQL이 없습니다.  pip install -r requirements.txt  를 먼저 하세요.")

CONFIG_PATH = os.path.join(HERE, "db_config.json")

DEF_HOST = "127.0.0.1"
DEF_PORT = 3306
DEF_DB = "spot_welding"
DEF_USER = "spot"


def ask(label, default):
    v = input(f"{label} [{default}]: ").strip()
    return v or str(default)


def main():
    print("=" * 62)
    print(" 용접조건 서버 - MariaDB 최초 설정")
    print("=" * 62)
    print()

    host = ask("MariaDB 호스트", DEF_HOST)
    port = int(ask("포트", DEF_PORT))
    admin_user = ask("관리자 계정", "root")
    admin_pw = getpass.getpass(f"{admin_user} 비밀번호 (입력해도 안 보입니다): ")

    dbname = ask("만들 데이터베이스 이름", DEF_DB)
    app_user = ask("앱이 쓸 계정 이름", DEF_USER)
    app_pw = getpass.getpass(f"{app_user} 계정에 쓸 새 비밀번호: ")
    if not app_pw:
        raise SystemExit("비밀번호를 비워둘 수 없습니다.")

    # ── 1) 관리자로 접속 ─────────────────────────────────────
    print("\n[1] MariaDB 접속 확인")
    try:
        admin = pymysql.connect(host=host, port=port, user=admin_user,
                                password=admin_pw, charset="utf8mb4",
                                cursorclass=DictCursor, autocommit=True)
    except Exception as e:                      # noqa: BLE001
        raise SystemExit(
            f"  ✗ 접속 실패: {e}\n\n"
            f"  확인할 것:\n"
            f"    - MariaDB 서비스가 실행 중인가 (services.msc 에서 MariaDB 확인)\n"
            f"    - 포트가 {port} 가 맞는가\n"
            f"    - {admin_user} 비밀번호가 맞는가"
        )
    with admin.cursor() as c:
        c.execute("SELECT VERSION() AS v")
        ver = c.fetchone()["v"]
    print(f"  ✓ 접속 성공 - {ver}")

    # ── 2) 데이터베이스 ──────────────────────────────────────
    print(f"\n[2] 데이터베이스 '{dbname}'")
    with admin.cursor() as c:
        c.execute("SELECT COUNT(*) AS n FROM INFORMATION_SCHEMA.SCHEMATA "
                  "WHERE SCHEMA_NAME = %s", (dbname,))
        exists = c.fetchone()["n"]
        c.execute(f"CREATE DATABASE IF NOT EXISTS `{dbname}` "
                  f"DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci")
    print(f"  ✓ {'이미 있어서 그대로 씁니다' if exists else '새로 만들었습니다'} (utf8mb4)")

    # ── 3) 앱 계정 ───────────────────────────────────────────
    print(f"\n[3] 앱 계정 '{app_user}'@'localhost'")
    with admin.cursor() as c:
        c.execute("SELECT COUNT(*) AS n FROM mysql.user "
                  "WHERE User = %s AND Host = 'localhost'", (app_user,))
        had = c.fetchone()["n"]
        # 있으면 비밀번호를 이번 값으로 맞춰준다(다시 돌려도 설정과 어긋나지 않게)
        c.execute(f"CREATE USER IF NOT EXISTS `{app_user}`@'localhost' "
                  f"IDENTIFIED BY %s", (app_pw,))
        c.execute(f"ALTER USER `{app_user}`@'localhost' IDENTIFIED BY %s", (app_pw,))
        c.execute(f"GRANT ALL PRIVILEGES ON `{dbname}`.* TO `{app_user}`@'localhost'")
        c.execute("FLUSH PRIVILEGES")
    print(f"  ✓ {'비밀번호를 새로 맞췄습니다' if had else '새로 만들었습니다'} "
          f"- {dbname} 에만 권한이 있습니다")
    print("    (localhost 전용입니다. 팀원 PC는 MariaDB에 직접 안 붙고 Flask 5000번에만 붙습니다)")
    admin.close()

    # ── 4) 설정 파일 ─────────────────────────────────────────
    print(f"\n[4] {os.path.basename(CONFIG_PATH)}")
    if os.path.exists(CONFIG_PATH):
        bak = CONFIG_PATH + ".bak"
        os.replace(CONFIG_PATH, bak)
        print(f"  · 기존 파일을 {os.path.basename(bak)} 로 옮겼습니다")
    cfg = {"host": host, "port": port, "user": app_user,
           "password": app_pw, "database": dbname, "charset": "utf8mb4"}
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    print(f"  ✓ 저장했습니다 (.gitignore 에 있어 git에는 안 올라갑니다)")

    # ── 5) 앱 계정으로 테이블까지 ────────────────────────────
    print("\n[5] 앱 계정으로 접속해서 테이블 생성")
    import importlib
    import db
    importlib.reload(db)          # 방금 쓴 설정 파일을 다시 읽게
    try:
        db.init_db()
        n = db.count_records()
        s = db.count_spec_entries()
    except Exception as e:        # noqa: BLE001
        raise SystemExit(f"  ✗ 실패: {e}")
    print(f"  ✓ 준비 완료 - records {n}건 / spec_entries {s}건")

    print("\n" + "=" * 62)
    if n == 0:
        print(" 다음 단계: 기존 5,776건을 옮깁니다")
        print("     python migrate_sqlite_to_mariadb.py            (확인만)")
        print("     python migrate_sqlite_to_mariadb.py --commit   (실제 이관)")
    else:
        print(f" 이미 {n}건이 들어 있습니다. 이관이 끝났다면 서버를 켜세요:")
        print("     python app.py")
    print("=" * 62)


if __name__ == "__main__":
    main()
