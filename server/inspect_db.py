# -*- coding: utf-8 -*-
"""DB에 뭐가 언제 누구를 통해 들어왔는지 훑어본다. 아무것도 안 지운다.

    python inspect_db.py

더미/테스트 데이터가 섞였을 때 무엇을 지울지 정하는 용도.
지우는 건 clean_db.py 가 한다.
"""
import os, sys, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import db

conn = db.get_conn()
try:
    def q(sql, p=()): return conn.execute(sql, p).fetchall()

    print("=" * 66)
    print(f" 대상: {db.describe_target()}")
    print("=" * 66)

    n = q("SELECT COUNT(*) AS n FROM `records`")[0]["n"]
    print(f"\n[1] records 전체 {n}건 - 출처별")
    for r in q("SELECT `source` AS s, COUNT(*) AS n FROM `records` GROUP BY `source` ORDER BY n DESC"):
        print(f"      {r['s']:12s} {r['n']:6d}건")

    print(f"\n[2] 차종(drawing)별 - 시딩한 15개 외에 뭐가 있나")
    known = {"NX5 DASH","NX5 SIDE","CN8 QTR","NQ5a DASH","NQ5a FAPRON MAIN RH",
             "NQ5a FAPRON MBR LH","NQ5a FAPRON MBR RH","NQ5a QTR LH","NQ5a QTR RH",
             "NQ5a PE DR FRT","NQ5a PE DR REAR","LX3 QTR LH","LX3 QTR RH",
             "LX3 S_SILL","LX3 EXTN"}
    for r in q("""SELECT `drawing` AS d, `source` AS s, COUNT(*) AS n,
                         MIN(`created_at`) AS a, MAX(`created_at`) AS b
                  FROM `records` GROUP BY `drawing`, `source` ORDER BY b DESC"""):
        mark = "" if (r["d"] in known and r["s"] == "실측") else "   ← 확인 필요"
        d = r["d"] or "(빈칸)"
        print(f"      {d:26s} {r['s']:8s} {r['n']:5d}건  {str(r['a'])[:16]}~{str(r['b'])[:16]}{mark}")

    print(f"\n[3] 최근 들어온 20건")
    for r in q("""SELECT `id`,`created_at` AS t,`source` AS s,`user_name` AS u,`drawing` AS d,
                         `mat1`,`thk1`,`mat2`,`thk2`,`current` AS c,`time_cy` AS tc,`force` AS f
                  FROM `records` ORDER BY `id` DESC LIMIT 20"""):
        print(f"      #{r['id']:<6} {str(r['t'])[:16]} {r['s']:6s} {str(r['u'] or '-'):8s} "
              f"{str(r['d'] or '-')[:20]:20s} {r['mat1']} {r['thk1']} + {r['mat2']} {r['thk2']}"
              f"  {r['c']}kA/{r['tc']}CY/{r['f']}")

    print(f"\n[4] 조건표 등록 이력 (웹 업로드로 들어온 것)")
    rows = q("SELECT * FROM `seeded_files` ORDER BY `id` DESC")
    if not rows:
        print("      없음 - 웹 업로드로 들어온 건 없다는 뜻")
    for r in rows:
        print(f"      #{r['id']:<4} {str(r['uploaded_at'])[:16]}  {str(r['uploaded_by'] or '-'):8s} "
              f"'{r['drawing']}' {r['n_rows']}건  <- {r['filename'][:40]}")

    print(f"\n[5] 물리적으로 이상한 값 (0건이어야 정상)")
    checks = [("전류 20kA 초과", "`current` > 20"), ("전류 3kA 미만", "`current` < 3"),
              ("시간 50CY 초과", "`time_cy` > 50"), ("시간 5CY 미만", "`time_cy` < 5"),
              ("가압력 100 미만", "`force` < 100"), ("가압력 600 초과", "`force` > 600"),
              ("총두께 0.3 미만", "`total_thk` < 0.3"), ("총두께 10 초과", "`total_thk` > 10")]
    bad = 0
    for label, cond in checks:
        m = q(f"SELECT COUNT(*) AS n FROM `records` WHERE {cond}")[0]["n"]
        if m:
            bad += m
            print(f"      ★ {label:16s} {m}건")
    if not bad:
        print("      전부 0건")

    n_spec = q('SELECT COUNT(*) AS n FROM `spec_entries`')[0]['n']
    print(f"\n[6] spec_entries {n_spec}건")
    # status는 2026-09-02에 붙인 컬럼이라, 옛 DB에는 없을 수 있다.
    has_status = 'status' in {c['c'] for c in q(
        "SELECT COLUMN_NAME AS c FROM INFORMATION_SCHEMA.COLUMNS "
        "WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'spec_entries'")}
    if has_status:
        print("      상태별 - '확정'만 fetch_all_specs()로 나간다")
        for r in q("SELECT `status` AS s, COUNT(*) AS n FROM `spec_entries` "
                   "GROUP BY `status` ORDER BY n DESC"):
            mark = '' if r['s'] == '확정' else '   <- 조회에 안 쓰임'
            print(f"        {str(r['s']):10s} {r['n']:4d}건{mark}")
    else:
        print("      ! status 컬럼이 없습니다 - 서버를 한 번 재시작하면 붙습니다"
              " (db.init_db()의 _migrate)")
    for r in q("""SELECT `source_file` AS f, `user_name` AS u, COUNT(*) AS n, MAX(`updated_at`) AS t
                  FROM `spec_entries` GROUP BY `source_file`, `user_name` ORDER BY t DESC LIMIT 10"""):
        print(f"      {str(r['f'] or '-')[:34]:34s} {str(r['u'] or '-'):8s} {r['n']:4d}건  {str(r['t'])[:16]}")
finally:
    conn.close()
