# -*- coding: utf-8 -*-
"""NQ5a 신규 조건표 8개를 서버 학습 DB(usage.db)에 '실측'으로 반영한다.
2026-08-26 1회성 시딩 스크립트 - LX3/CN8을 처음 시딩할 때와 같은 방식(단, 아래
"중요 - pulses[1] 수정" 항목만 그때와 다르다).

대상 파일 (data/raw/condition_db/에도 같은 파일이 있어야 GUI 정확일치에도 쓰임):
    NQ5a DASH 용접조건 기준표 (2025.10.24) 조건기입완료.xlsx
    NQ5a FAPRON MAIN RH 용접조건 기준표(2025.11.07 기입완료).xlsx
    NQ5a FAPRON MBR LH 용접조건 기준표 (2025.11.04 입력완료).xlsx
    NQ5a FAPRON MBR RH 용접조건 기준표 (2025.11.04 입력완료).xlsx
    NQ5a QTR LH 용접조건 기준표 (2025.11.17 박판 300 350).xlsx
    NQ5a QTR RH 용접조건 기준표 (2025.11.17 박판 300 350).xlsx
    (FRT) NQ5a_PE DR 판넬조건표(251201) 타점변경.xlsx   -- PE DR 신규 파서로 추가
    [REAR] NQ5a_PE DR 판넬조건표(251201).xlsx           -- PE DR 신규 파서로 추가

중요 - pulses[1]을 쓰는 이유 (2026-08-26에 발견한 문제):
    처음엔 r["pulses"][0](1통전)을 그대로 썼는데, 8개 파일 전부(그리고 이미
    심어져 있던 LX3 3종까지) 확인해보니 1통전은 재질조합과 무관하게 거의
    항상 같은 값(전류≈6, 시간≈50 - PE DR은 50/8)으로 고정된 "예비/예열
    통전"이었다. 실제로 재질·두께 조합에 따라 달라지는 "진짜" 용접조건은
    2통전(pulses[1])이었다 - 예:
        NQ5a DASH: pulses[0]은 580행 중 단 1종류(6.0, 50.0)뿐인데
                   pulses[1]은 17종류로 다양했다.
    그래서 pulses[0] 대신 pulses[1]을 '이 조합의 용접조건'으로 심는다.
    pulses[1]의 시간(CY)이 비어 있는 행(데이터 입력 누락으로 보임)은
    학습에 못 쓰므로 자동으로 건너뛴다(기타 이유로 건너뜀 카운트에 잡힘).

    주의: 예전에 이미 LX3/CN8을 pulses[0] 기준으로 심었다면, 그 시딩분도
    같은 문제를 안고 있을 가능성이 높다 - 담당자 확인/재시딩이 필요할 수
    있다(이 스크립트는 새로 심는 8개 파일만 처리한다).

사용법 (서버는 꺼둔 상태에서 돌리는 걸 권장 - 동시 쓰기 충돌 방지):
    cd spot_welding_v2\\server
    python seed_nq5a.py --source "C:\\Users\\KDT58\\Desktop\\기업프로젝트 실 자료\\조건표"

--source를 안 주면 data/raw/condition_db/ 에서 같은 이름 파일을 찾는다(먼저
그 폴더에 복사해뒀다면 그걸로 충분 - 8개 파일 모두 이미 복사돼 있다).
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
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'condition_engine'))

import db                      # noqa: E402
import legacy_converter as lc  # noqa: E402

FILES = {
    "NQ5a DASH 용접조건 기준표 (2025.10.24) 조건기입완료.xlsx": "NQ5a DASH",
    "NQ5a FAPRON MAIN RH 용접조건 기준표(2025.11.07 기입완료).xlsx": "NQ5a FAPRON MAIN RH",
    "NQ5a FAPRON MBR LH 용접조건 기준표 (2025.11.04 입력완료).xlsx": "NQ5a FAPRON MBR LH",
    "NQ5a FAPRON MBR RH 용접조건 기준표 (2025.11.04 입력완료).xlsx": "NQ5a FAPRON MBR RH",
    "NQ5a QTR LH 용접조건 기준표 (2025.11.17 박판 300 350).xlsx": "NQ5a QTR LH",
    "NQ5a QTR RH 용접조건 기준표 (2025.11.17 박판 300 350).xlsx": "NQ5a QTR RH",
    "(FRT) NQ5a_PE DR 판넬조건표(251201) 타점변경.xlsx": "NQ5a PE DR FRT",
    "[REAR] NQ5a_PE DR 판넬조건표(251201).xlsx": "NQ5a PE DR REAR",
}

DEFAULT_SOURCE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'raw', 'condition_db')


def main():
    ap = argparse.ArgumentParser(description="NQ5a 조건표 8개를 usage.db에 '실측'으로 시딩")
    ap.add_argument('--source', default=DEFAULT_SOURCE,
                     help="원본 xlsx들이 있는 폴더 (기본: data/raw/condition_db/)")
    args = ap.parse_args()

    missing = [fn for fn in FILES if not os.path.exists(os.path.join(args.source, fn))]
    if missing:
        print(f"이 폴더에서 못 찾은 파일 {len(missing)}개 (경로 확인해주세요: {args.source}):")
        for fn in missing:
            print("  -", fn)
        return

    db.init_db()
    before = db.count_records()
    inserted = 0
    skipped_panel_count = 0
    skipped_no_pulse = 0
    skipped_outlier = 0
    skipped_other = 0
    outlier_samples = []

    for fn, label in FILES.items():
        rows = lc.read_legacy(os.path.join(args.source, fn))
        for r in rows:
            panels = [{"material": m, "thickness": t} for (_pn, m, t) in r["panels"] if m and t is not None]
            if len(panels) < 2 or len(panels) > 4:
                skipped_panel_count += 1
                continue
            pulses = r["pulses"]
            if len(pulses) < 2 or pulses[1][0] is None or pulses[1][1] is None:
                skipped_no_pulse += 1
                continue
            current, time_cy = pulses[1]   # 2통전 = 재질조합별로 실제 달라지는 진짜 조건
            # 이상치 가드 (2026-08-26 추가): 오늘 REAR PE DR 파일에서 원본 표
            # 자체에 전류/시간 값이 뒤바뀌어 입력된 행 2건(450/9, 480/9.2)을
            # 실제로 발견했다 - 이 파일 다른 모든 행은 전류 6~10 / 시간 200~550
            # 범위였는데 이 두 행만 전류 칸에 시간대 값이 들어가 있었다. 학습
            # DB에 전류=450kA 같은 물리적으로 불가능한 값이 그대로 들어가는 걸
            # 막기 위해, 지금까지 실제로 확인된 모든 파일의 정상 범위를 넉넉히
            # 벗어나면(전류 50 초과, 시간 1000 초과/0 이하) 자동 삽입하지 않고
            # 사람이 원본을 다시 확인하도록 건너뛴다.
            if current is None or current <= 0 or current > 50 or \
               time_cy is None or time_cy <= 0 or time_cy > 1000:
                skipped_outlier += 1
                if len(outlier_samples) < 20:
                    outlier_samples.append((label, r.get("타점"), current, time_cy))
                continue
            force = r.get("가압력")
            try:
                db.insert_record(panels, current=current, time_cy=time_cy, force=force,
                                  source="실측", drawing=label)
                inserted += 1
            except Exception as e:
                skipped_other += 1
                print("건너뜀:", e)

    after = db.count_records()
    print(f"시딩 전 {before}건 -> 시딩 후 {after}건 (신규 {inserted}건 삽입)")
    if skipped_panel_count:
        print(f"판넬 2~4장 조건에 안 맞아 건너뜀: {skipped_panel_count}건")
    if skipped_no_pulse:
        print(f"2통전(전류/시간) 값이 비어 있어 건너뜀: {skipped_no_pulse}건")
    if skipped_outlier:
        print(f"\n⚠️ 전류/시간 값이 정상 범위를 벗어나 건너뜀: {skipped_outlier}건 "
              f"(원본 표 확인 필요 - 전류·시간 칸이 뒤바뀌었을 가능성)")
        for label, seq, cur, t in outlier_samples:
            print(f"   - {label} 계열/타점={seq}: 전류={cur}, 시간={t}")
    if skipped_other:
        print(f"기타 이유로 건너뜀: {skipped_other}건")
    print("\n다음 재학습(POST /retrain 또는 새벽 2시 자동)부터 이 데이터가 반영됩니다.")


if __name__ == '__main__':
    main()
