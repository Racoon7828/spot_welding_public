# -*- coding: utf-8 -*-
"""2026-08-26 발견: generate_report.py의 _log_usage()가 pulses[0](1통전, 예열용
고정값)을 계속 서버에 기록하고 있던 버그(seed_nq5a.py에서 먼저 발견했던 것과
같은 문제, 단 이쪽은 "실사용 중 실시간 로깅" 경로라 지금까지 계속 진행형으로
운영 usage.db를 오염시켜 왔다) - 코드 자체는 이미 고쳤음(pulses[1]을 쓰도록
수정, condition_engine/generate_report.py의 _log_usage()).

이 스크립트는 코드 수정 "이전에" 이미 usage.db에 쌓인 실사용 로깅 기록 중,
같은 (전류,시간) 쌍이 서로 다른 재질조합 여러 개에서 반복되는(=재질과 무관한
고정값일 가능성이 높은) 레코드를 찾아 보여준다. 실제로 지워도 되는지는
확실한 것(NQ5a DASH의 6.0/50.0처럼 이미 알려진 1통전 고정값과 정확히 일치하는
경우)만 자동으로 표시하고, 나머지 애매한 것들은 "검토 필요"로만 표시한다 -
확실하지 않은 걸 함부로 지우지 않는다는 원칙 그대로.

사용법:
    cd spot_welding_v2/server
    python ../../audit_live_log_pulses0.py           # 조회만, 아무것도 안 지움
    python ../../audit_live_log_pulses0.py --delete-confirmed   # 확실한 것만 삭제(백업 자동)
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
import sqlite3
import shutil
import time
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__)) if '__file__' in dir() else os.getcwd()
DB_PATH = os.environ.get('USAGE_DB_PATH') or os.path.join(HERE, 'usage.db')

# 이미 확실히 알고 있는 1통전(예열) 고정값들 - 이번 세션에서 확인된 것만.
# (전류, 시간) 정확히 일치하면 "확실한 오염"으로 본다. 다른 조건표의 1통전
# 값은 아직 개별 확인 전이라 여기 없음 - 필요하면 추가.
KNOWN_PREHEAT_PAIRS = {
    (6.0, 50.0),   # NQ5a DASH의 1통전 고정값 (2026-08-26 확인)
}


def base(m):
    if not m:
        return m
    return m.split()[0].split('(')[0].strip()


def main():
    if not os.path.exists(DB_PATH):
        print(f'[오류] usage.db를 찾을 수 없음: {DB_PATH}')
        sys.exit(1)

    delete_confirmed = '--delete-confirmed' in sys.argv

    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.execute("""SELECT id,mat1,thk1,mat2,thk2,mat3,thk3,mat4,thk4,
                          current,time_cy,force,source,drawing
                   FROM records
                   WHERE (mat1 LIKE '% %' OR mat1 LIKE '%(%')""")
    rows = cur.fetchall()
    print(f'실사용 로깅으로 보이는(재질에 코팅스펙 포함) 레코드: {len(rows)}건')

    pair_to_combos = defaultdict(set)
    pair_to_rows = defaultdict(list)
    for r in rows:
        rid, mat1, thk1, mat2, thk2, mat3, thk3, mat4, thk4, current, time_cy, force, source, drawing = r
        if current is None or time_cy is None:
            continue
        combo = (base(mat1), base(mat2), base(mat3), base(mat4))
        key = (round(current, 2), round(time_cy, 2))
        pair_to_combos[key].add(combo)
        pair_to_rows[key].append(r)

    suspects = {k: v for k, v in pair_to_combos.items() if len(v) >= 4}
    print(f'\n서로 다른 재질조합 4개 이상에서 반복되는 (전류,시간) 고정쌍: {len(suspects)}개')

    confirmed_ids = []
    review_ids = []
    for k in sorted(suspects, key=lambda x: -len(pair_to_rows[x])):
        rs = pair_to_rows[k]
        is_known = k in KNOWN_PREHEAT_PAIRS
        tag = '🚨 확실(알려진 1통전 고정값과 일치)' if is_known else '⚠️ 검토 필요(패턴은 의심되나 미확인)'
        print(f'  전류/시간={k}  레코드수={len(rs)}  재질조합수={len(suspects[k])}  {tag}')
        for r in rs:
            if is_known:
                confirmed_ids.append(r[0])
            else:
                review_ids.append(r[0])

    print(f'\n확실한 오염(자동 삭제 대상): {len(confirmed_ids)}건')
    print(f'검토 필요(사람 판단 필요, 자동 삭제 안 함): {len(review_ids)}건')

    if not delete_confirmed:
        print('\n(조회만 했습니다. 확실한 오염분을 실제로 지우려면')
        print(' python audit_live_log_pulses0.py --delete-confirmed 로 다시 실행하세요.)')
        con.close()
        return

    if not confirmed_ids:
        print('\n삭제할 확실한 오염 레코드가 없습니다.')
        con.close()
        return

    backup_path = DB_PATH + f'.backup_live_log_pulses0_{time.strftime("%Y%m%d_%H%M%S")}'
    shutil.copy2(DB_PATH, backup_path)
    print(f'\n백업 생성: {backup_path}')

    placeholders = ','.join('?' * len(confirmed_ids))
    cur.execute(f'DELETE FROM records WHERE id IN ({placeholders})', confirmed_ids)
    con.commit()
    print(f'{len(confirmed_ids)}건 삭제 완료. 재학습(/retrain) 한 번 더 필요합니다.')
    con.close()


if __name__ == '__main__':
    main()
