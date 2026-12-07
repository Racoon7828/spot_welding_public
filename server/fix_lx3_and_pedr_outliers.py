# -*- coding: utf-8 -*-
"""audit_usage_db.py로 확인된 문제 2건을 실제로 고치는 1회성 스크립트
(2026-08-26).

*** 반드시 도경님 컴퓨터에서, spot_welding_v2/server/ 안에서 직접 실행 ***
(sqlite라 브릿지로는 Claude가 대신 못 돌림)

이 스크립트가 하는 일 (실행 전 usage.db를 자동으로 백업합니다):

1) 이상치 2건 삭제 - `[REAR] NQ5a_PE DR 판넬조건표` 원본 자체의 오타로
   전류=450/480, 시간=9/9.2가 그대로 들어간 실측 기록 2건을 지운다
   (audit_usage_db.py가 찾아낸 그 2건 - 조건: 전류>50 또는 시간<=0/>1000,
   현재 DB엔 이 2건만 해당됨).

2) LX3 4개 파일(EXTN/QTR_LH/QTR_RH/S_SILL) 재시딩 - audit_usage_db.py 실행
   결과, drawing='EXTN.xlsx'/'QTR_LH.xlsx'/'QTR_RH.xlsx'/'S_SILL.xlsx'로
   심어진 기존 실측 기록(총 1,175건)이 전부 표준편차 0에 가까운 "전류
   6.0/시간 50" 고정값이었음을 확인함 - 이건 재질조합과 무관한 예열용
   1통전(pulses[0]) 값이 심어진 것(2026-08-26에 NQ5a 신규 파일 작업하며
   처음 발견한 버그와 동일 - 그때는 새 파일에서만 고쳤는데, 이번에
   운영 DB를 실제로 열어보니 예전에 이미 심어진 이 4개 파일도 같은
   버그였던 게 확인됨). 이 기록들을 전부 지우고, 재질조합별로 실제
   달라지는 2통전(pulses[1])값으로 다시 심는다 - `seed_nq5a.py`와 완전히
   같은 방식(이상치 가드 포함), drawing 라벨만 "LX3 EXTN" 등으로 새로
   붙여서 예전 버그 있던 데이터와 구분되게 한다.

CN8 계열(drawing이 'CN8_...'로 시작하는 것)은 표준편차가 다 정상 범위라
이번엔 안 건드림 - 원래 xlsx가 아니라 이미 "실제조건" 값만 골라 정리된
파생 CSV에서 왔기 때문에 이 pulses[0]/[1] 혼동 자체가 없었던 것으로 보임.

사용법:
    cd spot_welding_v2\\server
    python fix_lx3_and_pedr_outliers.py
    (확인 문구가 뜨면 y 입력해야 실제로 진행됨 - 그냥 실행만 해보면 계획만
    보여주고 아무것도 안 지움)
"""

# ── 2026-09-01 MariaDB 전환 안내 ─────────────────────────────────────
# 이 파일은 SQLite(usage.db) 시절에 한 번 돌리고 끝난 1회성 스크립트다.
# 지금 저장소는 MariaDB를 쓰므로 그대로는 돌지 않는다. 기록으로 남겨둔다
# (무슨 문제를 어떻게 고쳤는지가 위 독스트링에 있다).
# 다시 돌려야 할 일이 생기면 db.get_conn()을 쓰도록 고쳐서 쓸 것.
if __name__ == "__main__":
    raise SystemExit(
        "이 스크립트는 SQLite 시절의 1회성 도구입니다(2026-08 실행 완료).\n"
        "지금은 MariaDB를 쓰므로 그대로 실행되지 않습니다 - 내용은 참고용으로만 두세요."
    )

from __future__ import annotations
import os
import sys
import shutil
import sqlite3
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'condition_engine'))

import db                      # noqa: E402
import legacy_converter as lc  # noqa: E402

CONDITION_DB_DIR = os.path.join(HERE, '..', 'data', 'raw', 'condition_db')

LX3_FILES = {
    "LX3_EXTN_REV03_240921.xlsx": "LX3 EXTN",
    "LX3_QTR_LH_240507.xlsx": "LX3 QTR LH",
    "LX3_QTR_RH_240507.xlsx": "LX3 QTR RH",
    "LX3_S_SILL_REV3_241007.xlsx": "LX3 S_SILL",
}
OLD_LX3_DRAWINGS = ["EXTN.xlsx", "QTR_LH.xlsx", "QTR_RH.xlsx", "S_SILL.xlsx"]


def backup_db():
    ts = time.strftime("%Y%m%d_%H%M%S")
    backup_path = db.DB_PATH + f".backup_{ts}"
    shutil.copy2(db.DB_PATH, backup_path)
    print(f"백업 완료: {backup_path}")
    return backup_path


def plan():
    conn = sqlite3.connect(db.DB_PATH)
    conn.row_factory = sqlite3.Row
    outliers = conn.execute(
        "SELECT id, drawing, current, time_cy FROM records "
        "WHERE current IS NOT NULL AND (current <= 0 OR current > 50) "
        "   OR time_cy IS NOT NULL AND (time_cy <= 0 OR time_cy > 1000)"
    ).fetchall()
    old_lx3_count = conn.execute(
        "SELECT COUNT(*) FROM records WHERE source='실측' AND drawing IN (?,?,?,?)",
        OLD_LX3_DRAWINGS,
    ).fetchone()[0]
    conn.close()
    return outliers, old_lx3_count


def main():
    if not os.path.exists(db.DB_PATH):
        print(f"usage.db를 못 찾았습니다: {db.DB_PATH}")
        return

    outliers, old_lx3_count = plan()

    print("=== 실행 계획 ===")
    print(f"1) 이상치 삭제 대상: {len(outliers)}건")
    for r in outliers:
        print(f"   id={r['id']} drawing={r['drawing']} current={r['current']} time_cy={r['time_cy']}")
    print(f"2) 기존 LX3 실측 삭제 대상 (drawing={OLD_LX3_DRAWINGS}): {old_lx3_count}건")
    print(f"   -> 삭제 후 LX3 4개 파일을 pulses[1] 기준으로 재시딩합니다.")

    if old_lx3_count == 0 and not outliers:
        print("\n고칠 게 없습니다 - 이미 정리된 상태로 보입니다. 종료.")
        return

    ans = input("\n정말 진행할까요? usage.db는 자동 백업됩니다. (y/N): ").strip().lower()
    if ans != 'y':
        print("취소했습니다. 아무것도 바꾸지 않았습니다.")
        return

    backup_db()

    conn = db.get_conn()
    try:
        cur = conn.execute(
            "DELETE FROM records WHERE current IS NOT NULL AND (current <= 0 OR current > 50) "
            "   OR time_cy IS NOT NULL AND (time_cy <= 0 OR time_cy > 1000)"
        )
        deleted_outliers = cur.rowcount
        cur = conn.execute(
            "DELETE FROM records WHERE source='실측' AND drawing IN (?,?,?,?)",
            OLD_LX3_DRAWINGS,
        )
        deleted_lx3 = cur.rowcount
        conn.commit()
    finally:
        conn.close()

    print(f"\n삭제 완료: 이상치 {deleted_outliers}건, 기존 LX3(버그있던 것) {deleted_lx3}건")

    inserted = 0
    skipped_no_pulse = 0
    skipped_outlier = 0
    for fn, label in LX3_FILES.items():
        path = os.path.join(CONDITION_DB_DIR, fn)
        if not os.path.exists(path):
            print(f"경고: {path} 없음 - 이 파일은 재시딩 못 함")
            continue
        rows = lc.read_legacy(path)
        for r in rows:
            panels = [{"material": m, "thickness": t} for (_pn, m, t) in r["panels"] if m and t is not None]
            if len(panels) < 2 or len(panels) > 4:
                continue
            pulses = r["pulses"]
            if len(pulses) < 2 or pulses[1][0] is None or pulses[1][1] is None:
                skipped_no_pulse += 1
                continue
            current, time_cy = pulses[1]
            if current is None or current <= 0 or current > 50 or \
               time_cy is None or time_cy <= 0 or time_cy > 1000:
                skipped_outlier += 1
                print(f"   이상치라 건너뜀: {label} 전류={current} 시간={time_cy}")
                continue
            force = r.get("가압력")
            db.insert_record(panels, current=current, time_cy=time_cy, force=force,
                              source="실측", drawing=label)
            inserted += 1

    print(f"\nLX3 재시딩 완료: {inserted}건 신규 삽입 "
          f"(2통전 값 없어서 건너뜀 {skipped_no_pulse}건, 이상치라 건너뜀 {skipped_outlier}건)")
    print("\n다음 재학습(POST /retrain 또는 새벽 2시 자동)부터 이 데이터가 반영됩니다.")
    print("문제 생기면 위에서 만든 .backup_* 파일을 usage.db로 다시 복사하면 원상복구됩니다.")


if __name__ == '__main__':
    main()
