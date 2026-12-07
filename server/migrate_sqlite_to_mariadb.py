# -*- coding: utf-8 -*-
"""usage.db(SQLite) -> MariaDB 1회성 이관 스크립트. 2026-09-01.

*** 도경님 컴퓨터에서 직접 실행 ***  (MariaDB가 그 PC에 있으므로)

    cd spot_welding_v3\\server
    python migrate_sqlite_to_mariadb.py            # 먼저 이걸로 확인만
    python migrate_sqlite_to_mariadb.py --commit   # 실제로 옮기기

하는 일:
  1) db_config.json으로 MariaDB에 붙어 DB·테이블을 만든다(없으면)
  2) usage.db의 records / spec_entries를 통째로 읽어 넣는다
  3) 양쪽 건수와 합계를 비교해서 같은지 확인한다

원본 usage.db는 읽기 전용으로만 열고 절대 안 건드린다 - 이관이 잘못돼도
언제든 다시 돌릴 수 있게 남겨둔다.

id를 원본 그대로 유지한다. 나중에 "그때 그 id" 로 대조할 일이 생기고,
AUTO_INCREMENT는 마지막에 max(id)+1로 맞춰 준다.
"""
from __future__ import annotations
import argparse
import os
import sqlite3
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import db  # noqa: E402

BATCH = 500


def _sqlite_rows(path, table):
    if not os.path.exists(path):
        raise SystemExit(f"SQLite 파일을 못 찾았습니다: {path}")
    con = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    try:
        try:
            rows = con.execute(f"SELECT * FROM {table}").fetchall()
        except sqlite3.OperationalError:
            return []          # 그 테이블이 아직 없던 시절의 파일
        return [dict(r) for r in rows]
    finally:
        con.close()


def _insert_many(conn, table, rows):
    """dict 리스트를 그대로 INSERT. 컬럼은 첫 행 기준으로 잡는다."""
    if not rows:
        return 0
    cols = list(rows[0].keys())
    col_sql = ",".join(f"`{c}`" for c in cols)
    ph = ",".join(["?"] * len(cols))
    sql = f"INSERT INTO `{table}` ({col_sql}) VALUES ({ph})"
    done = 0
    for i in range(0, len(rows), BATCH):
        for r in rows[i:i + BATCH]:
            conn.execute(sql, tuple(r.get(c) for c in cols))
            done += 1
        conn.commit()
        print(f"    {done}/{len(rows)}건", end="\r", flush=True)
    print(f"    {done}/{len(rows)}건 완료      ")
    return done


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--commit", action="store_true",
                    help="실제로 옮긴다. 안 주면 읽어보고 건수만 알려준다.")
    ap.add_argument("--sqlite", default=db.LEGACY_SQLITE_PATH,
                    help="원본 usage.db 경로")
    ap.add_argument("--force", action="store_true",
                    help="대상 테이블에 이미 데이터가 있어도 그냥 넣는다(중복 위험)")
    args = ap.parse_args()

    print(f"원본  : {args.sqlite}")
    print(f"대상  : {db.describe_target()}")
    print()

    recs = _sqlite_rows(args.sqlite, "records")
    specs = _sqlite_rows(args.sqlite, "spec_entries")
    print(f"읽음  : records {len(recs)}건 / spec_entries {len(specs)}건")

    if recs:
        srcs = {}
        for r in recs:
            srcs[r.get("source")] = srcs.get(r.get("source"), 0) + 1
        print(f"        출처별 {srcs}")

    if not args.commit:
        print("\n(확인만 함 - 실제로 옮기려면 --commit 을 붙이세요)")
        return

    print("\nDB·테이블 준비 중...")
    db.init_db()

    conn = db.get_conn()
    try:
        n_rec = conn.execute("SELECT COUNT(*) AS n FROM `records`").fetchone()["n"]
        n_spec = conn.execute("SELECT COUNT(*) AS n FROM `spec_entries`").fetchone()["n"]
        if (n_rec or n_spec) and not args.force:
            raise SystemExit(
                f"\n대상 DB에 이미 데이터가 있습니다 (records {n_rec} / spec {n_spec}).\n"
                f"덮어쓰기 사고를 막으려고 여기서 멈춥니다.\n"
                f"  - 비우고 새로 넣으려면: python reset_db.py --yes  후 다시 실행\n"
                f"  - 그래도 그냥 넣으려면: --force"
            )

        print("\nrecords 이관")
        a = _insert_many(conn, "records", recs)
        print("spec_entries 이관")
        b = _insert_many(conn, "spec_entries", specs)

        # id를 원본 그대로 넣었으니 다음 번호를 max+1로 맞춰 준다
        for t in ("records", "spec_entries"):
            row = conn.execute(f"SELECT MAX(`id`) AS m FROM `{t}`").fetchone()
            if row and row["m"]:
                conn.execute(f"ALTER TABLE `{t}` AUTO_INCREMENT = {int(row['m']) + 1}")
        conn.commit()

        # ── 검산 ────────────────────────────────────────────────
        print("\n검산")
        ok = True
        for label, got, want in (("records", a, len(recs)),
                                 ("spec_entries", b, len(specs))):
            n = conn.execute(f"SELECT COUNT(*) AS n FROM `{label}`").fetchone()["n"]
            mark = "OK" if (n == want == got) else "★불일치"
            if n != want:
                ok = False
            print(f"  {label:14s} 원본 {want} -> 대상 {n}  {mark}")

        if recs:
            src_sum = round(sum(r["current"] for r in recs if r.get("current") is not None), 4)
            dst_sum = conn.execute(
                "SELECT ROUND(SUM(`current`),4) AS s FROM `records`").fetchone()["s"]
            same = abs(float(dst_sum or 0) - src_sum) < 0.01
            if not same:
                ok = False
            print(f"  전류 합계      원본 {src_sum} -> 대상 {dst_sum}  "
                  f"{'OK' if same else '★불일치'}")

        print("\n" + ("전부 일치합니다. 이관 완료." if ok
                      else "★ 불일치가 있습니다. 원본 usage.db는 그대로이니 확인 후 다시 하세요."))
    finally:
        conn.close()


if __name__ == "__main__":
    main()
