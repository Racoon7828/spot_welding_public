# -*- coding: utf-8 -*-
"""[REAR] NQ5a_PE DR 판넬조건표의 계열 5·6번 행(전류/시간 뒤바뀜) 원본 셀을
2026-08-26에 고쳤다(data/raw/condition_db/의 파일, 비고 칸에 수정 이력 남김).
이 스크립트는 그 고쳐진 값 2건을 운영 usage.db에 '실측'으로 추가한다 -
전에 fix_lx3_and_pedr_outliers.py가 이상치라고 자동으로 건너뛰었던 바로 그
2건.

*** 반드시 도경님 컴퓨터에서 직접 실행 *** (sqlite는 브릿지에서 못 씀)

사용법:
    cd spot_welding_v2\\server
    python insert_rear_pedr_fix.py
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

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'condition_engine'))

import db                      # noqa: E402
import legacy_converter as lc  # noqa: E402

PATH = os.path.join(HERE, '..', 'data', 'raw', 'condition_db',
                     '[REAR] NQ5a_PE DR 판넬조건표(251201).xlsx')


def main():
    db.init_db()
    before = db.count_records()
    rows = lc.read_legacy(PATH)
    inserted = 0
    for r in rows:
        if r.get('타점') not in ('5', '6'):
            continue
        panels = [{'material': m, 'thickness': t} for (_pn, m, t) in r['panels'] if m and t is not None]
        current, time_cy = r['pulses'][1]
        force = r.get('가압력')
        if current is None or not (0 < current <= 50) or time_cy is None or not (0 < time_cy <= 1000):
            print(f"⚠️ 타점 {r.get('타점')}: 여전히 이상치({current}/{time_cy}) - 건너뜀. "
                  f"원본 파일을 다시 확인해주세요.")
            continue
        rid = db.insert_record(panels, current=current, time_cy=time_cy, force=force,
                                source='실측', drawing='NQ5a PE DR REAR')
        print(f"삽입됨: id={rid} 타점={r.get('타점')} 전류={current} 시간={time_cy} 가압력={force}")
        inserted += 1
    after = db.count_records()
    print(f"\n{before}건 -> {after}건 (신규 {inserted}건)")
    print("다음 /retrain부터 반영됩니다.")


if __name__ == '__main__':
    main()
