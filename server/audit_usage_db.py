# -*- coding: utf-8 -*-
"""운영 usage.db 실측 데이터 검증 스크립트 (2026-08-26).

*** 이 스크립트는 이 폴더(spot_welding_v2/server/)에서, 도경님 컴퓨터에서
직접 실행해야 합니다 *** - sqlite 파일은 브릿지(디바이스 연결) 환경에서
읽기 자체가 안 돼서(파일 잠금 방식 문제) Claude가 대신 돌려볼 수 없습니다.

사용법:
    cd spot_welding_v2\\server
    python audit_usage_db.py

무엇을 확인하는가 (오늘 조건표 원본을 직접 열어보다가 발견한 두 가지 문제
유형을, 이미 심어진 운영 DB 안에서도 찾아본다):

1) 전류/시간 이상치 - 전류가 50을 넘거나 시간이 1000을 넘는(또는 0 이하인)
   기록. 오늘 REAR PE DR 원본 파일에서 전류·시간 칸이 실제로 뒤바뀌어
   입력된 행 2건(전류 450/480)을 찾았다 - 같은 유형의 실수가 예전에 이미
   심어진 데이터에도 있는지 확인.
2) 가압력 이상치 - 200~350이 정상 범위인데(12개 조건표 실사 기준)
   100 미만이거나 500 초과인 기록. 오늘 LX3_QTR_LH 원본에서 가압력=50인
   깨진 행(타점번호 '0', 판넬 구성도 이상함)을 발견했다 - 같은 값이 이미
   심어져 있는지 확인.
3) pulses[0] 버그 패턴 - source='실측'인 기록을 drawing별로 묶어서 전류의
   표준편차를 본다. 표준편차가 거의 0(예: <0.3)인데 서로 다른 재질조합이
   여러 개(고유 조합 5개 이상) 있다면, 그건 재질조합과 무관하게 거의
   고정된 값이 심어졌다는 뜻 - 오늘 발견한 "1통전(예열 펄스)을 잘못 심었던
   버그"와 같은 패턴이다. LX3/CN8은 이 스크립트가 처음 짜여지기 전에 이미
   심어져 있어서, 그때 pulses[0]/pulses[1] 중 뭘 썼는지 코드로 확인이
   안 된다 - 이 통계적 패턴으로 간접 추정하는 것.
4) 중복 행 - 재질조합+두께+전류+시간+force+drawing이 완전히 동일한 행이
   여러 개 있으면 개수와 함께 보여준다(오늘 LX3_QTR_LH 원본에서 완전히
   똑같은 행이 중복으로 읽힌 사례를 발견했음 - 원본 자체의 중복인지,
   과거 시딩 스크립트가 중복 삽입했는지 구분은 안 되지만 일단 존재 여부만
   확인).

이 스크립트는 DB를 수정하지 않습니다 - 읽기만 합니다.
"""
import os
import statistics
from collections import defaultdict

# 2026-09-01: SQLite 파일 대신 MariaDB(db.py)를 본다.
import db  # noqa: E402


def main():
    print(f"대상: {db.describe_target()}\n")
    conn = db.get_conn()
    try:
        rows = [dict(r) for r in conn.execute("SELECT * FROM `records`").fetchall()]
    finally:
        conn.close()

    print(f"전체 기록 {len(rows)}건 (source별: "
          f"{dict((s, sum(1 for r in rows if r['source']==s)) for s in set(r['source'] for r in rows))})")

    print("\n=== 1) 전류/시간 이상치 (전류>50 또는 시간<=0/>1000) ===")
    bad = [r for r in rows if r['current'] is not None and (r['current'] <= 0 or r['current'] > 50)
           or r['time_cy'] is not None and (r['time_cy'] <= 0 or r['time_cy'] > 1000)]
    print(f"{len(bad)}건")
    for r in bad[:30]:
        print(f"  id={r['id']} drawing={r['drawing']} source={r['source']} "
              f"mat=({r['mat1']}/{r['mat2']}/{r['mat3']}/{r['mat4']}) "
              f"current={r['current']} time_cy={r['time_cy']} force={r['force']}")
    if len(bad) > 30:
        print(f"  ... 외 {len(bad)-30}건 더")

    print("\n=== 2) 가압력 이상치 (force<100 또는 force>500) ===")
    bad_f = [r for r in rows if r['force'] is not None and (r['force'] < 100 or r['force'] > 500)]
    print(f"{len(bad_f)}건")
    for r in bad_f[:30]:
        print(f"  id={r['id']} drawing={r['drawing']} source={r['source']} "
              f"mat=({r['mat1']}/{r['mat2']}/{r['mat3']}/{r['mat4']}) "
              f"current={r['current']} time_cy={r['time_cy']} force={r['force']}")
    if len(bad_f) > 30:
        print(f"  ... 외 {len(bad_f)-30}건 더")

    print("\n=== 3) drawing별 전류 표준편차 (pulses[0] 버그 패턴 탐지) ===")
    by_drawing = defaultdict(list)
    for r in rows:
        if r['source'] == '실측' and r['current'] is not None:
            by_drawing[r['drawing']].append((r['current'], (r['mat1'], r['thk1'], r['mat2'], r['thk2'])))
    for drawing, vals in sorted(by_drawing.items(), key=lambda kv: str(kv[0])):
        currents = [c for c, _combo in vals]
        combos = set(combo for _c, combo in vals)
        if len(currents) < 5:
            continue
        std = statistics.pstdev(currents)
        mean = statistics.mean(currents)
        flag = "  <-- ⚠️ 의심 (표준편차 낮음+조합 다양함, pulses[0] 패턴일 수 있음)" \
            if std < 0.3 and len(combos) >= 5 else ""
        print(f"  {drawing}: n={len(currents)} 고유조합={len(combos)} "
              f"평균전류={mean:.2f} 표준편차={std:.3f}{flag}")

    print("\n=== 4) 완전 중복 행 (재질/두께/전류/시간/force/drawing 전부 동일) ===")
    seen = defaultdict(int)
    for r in rows:
        key = (r['mat1'], r['thk1'], r['mat2'], r['thk2'], r['mat3'], r['thk3'], r['mat4'], r['thk4'],
               r['current'], r['time_cy'], r['force'], r['drawing'])
        seen[key] += 1
    dups = {k: v for k, v in seen.items() if v > 1}
    total_dup_rows = sum(v for v in dups.values())
    print(f"중복 그룹 {len(dups)}개 (중복으로 겹치는 행 합계 {total_dup_rows}건)")
    for k, v in list(dups.items())[:15]:
        print(f"  x{v}: drawing={k[11]} mat=({k[0]}/{k[2]}/{k[4]}/{k[6]}) current={k[8]} time_cy={k[9]}")

    print("\n검사 끝 - 이 스크립트는 아무것도 수정하지 않았습니다.")


if __name__ == '__main__':
    main()
