# -*- coding: utf-8 -*-
"""usage.db를 처음부터 다시 채우는 통합 시딩 스크립트.

2026-08-31 대폭 개정. 바뀐 점 세 가지:

1) **시간 단위를 사이클로 통일한다.**
   조건표마다 통전시간이 밀리초로 적힌 것과 사이클로 적힌 것이 섞여 있었다.
   환산계수 16.67(=1000/60, 60Hz)을 데이터로 직접 측정해서 확인했다:
     - 같은 재질·두께 조합이 양쪽에 있는 6건의 시간 비율 중앙값 = 16.68
     - CN8 1통전 3CY  vs  LX3/NQ5a 1통전 50ms  (전류는 양쪽 다 6.0)
     - CN8 스퀴즈 3   vs  LX3 초기가압 50
     - 아진 확인: "스퀴즈 디폴트 3CY", "1통전 시간은 보통 3CY" + "통전은 50 정도"
   **파일이 아니라 값의 크기로 판단한다** - 같은 NX5 안에서도 DASH는 사이클,
   SIDE는 ms라서 파일 단위로 나누면 DASH 1,300건이 박살난다.
   100~199 구간은 모든 파일에서 0건이라 경계가 깔끔하다(사이클 최대 48, ms 최소 249).

2) **통전 전체와 스퀴즈를 저장한다.**
   예전엔 2통전(본통전)만 넣었다. 아진 확인으로 두 가지가 뒤집혔다:
     - "1통전은 라인고정값 아닙니다. 두께,재질등 경우에 따라 달라집니다"
     - "재질두께에 따라 3,4,5통전 다양하게 사용함"
   그래서 1/3/4통전과 스퀴즈, 통전 수까지 전부 DB에 넣는다.
   **학습 타깃은 그대로 current/time_cy/force(=본통전)** - 저장만 늘리고 ml.py는
   안 건드린다. 1통전 예외가 아직 50건뿐이라 지금 학습시키면 "항상 6.0"만 배운다.
   저장은 지금 안 하면 소급이 안 되고, 학습은 데이터가 쌓이면 언제든 다시 돌린다.

3) **CN8은 파생 CSV가 아니라 원본 엑셀을 쓴다.**
   CSV엔 개별 판두께가 없어서 thk1~4를 전부 NULL로 넣고 있었다(max_thk 피처 무용).
   원본엔 876행 전부 판두께가 있다. 원본이 없으면 CSV로 자동 폴백한다.

NX5 2개는 보류 해제됐다 - NX5 SIDE 932행을 전수 확인한 결과 파일 전체가 ms이고,
'83*N'은 다른 단위가 아니라 같은 ms의 반복 표기였다(헤더만 '시간(CY)'로 적힌 것).

사용법 (서버는 꺼둔 상태에서 실행 권장 - 동시 쓰기 충돌 방지):
    cd spot_welding_v2\\server
    python reseed_all.py --source "C:\\Users\\KDT58\\Desktop\\기업프로젝트 실 자료\\용접조건표_통합"

실행 후 서버를 재시작하고 POST /retrain을 한 번 호출해야 새 모델에 반영된다.
서버 재시작 시 db.init_db()가 돌면서 새 컬럼이 자동으로 붙는다(_migrate).
"""
from __future__ import annotations
import argparse
import csv
import datetime
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'condition_engine'))

import db                      # noqa: E402
import legacy_converter as lc  # noqa: E402

# ── 단위 환산 · 이상치 가드 ──────────────────────────────────────────
# 2026-09-01: 정의를 condition_engine/legacy_converter.py로 옮기고 여기서는
# 가져다 쓰기만 한다. 예전엔 이 파일에만 있어서 서버 DB는 사이클로 깨끗한데
# GUI가 만드는 결과 엑셀에는 ms가 그대로 찍혀 나갔다(2통전 시간 305 = 5초).
# 규칙이 한 곳에만 있으면 두 경로가 갈라질 수 없다.
#
# read_legacy()가 이미 정규화해서 돌려주므로 아래 호출들은 대부분 멱등이지만,
# 그대로 둔다 - 이 파일만 봐도 어떤 규칙이 적용되는지 읽히고, legacy_converter
# 쪽이 바뀌어도 시딩 기준은 여기서 한 번 더 보장된다.
from legacy_converter import (MS_PER_CYCLE, MS_THRESHOLD, MAX_CURRENT,   # noqa: E402,F401
                              MAX_CYCLES, to_cycles, sane_pulse)

CORE_FILES = {
    "(FRT) NQ5a_PE DR 판넬조건표(251201) 타점변경.xlsx": "NQ5a PE DR FRT",
    "[REAR] NQ5a_PE DR 판넬조건표(251201).xlsx": "NQ5a PE DR REAR",
    "NQ5a DASH 용접조건 기준표 (2025.10.24) 조건기입완료.xlsx": "NQ5a DASH",
    "NQ5a FAPRON MAIN RH 용접조건 기준표(2025.11.07 기입완료).xlsx": "NQ5a FAPRON MAIN RH",
    "NQ5a FAPRON MBR LH 용접조건 기준표 (2025.11.04 입력완료).xlsx": "NQ5a FAPRON MBR LH",
    "NQ5a FAPRON MBR RH 용접조건 기준표 (2025.11.04 입력완료).xlsx": "NQ5a FAPRON MBR RH",
    "NQ5a QTR LH 용접조건 기준표 (2025.11.17 박판 300 350).xlsx": "NQ5a QTR LH",
    "NQ5a QTR RH 용접조건 기준표 (2025.11.17 박판 300 350).xlsx": "NQ5a QTR RH",
    "●LX3 EXTN 판넬조건표_REV.03_240921.xlsx": "LX3 EXTN",
    "●LX3 QTR(LH) 판넬조건표_240507.xlsx": "LX3 QTR LH",
    "●LX3 QTR(RH) 판넬조건표_240507.xlsx": "LX3 QTR RH",
    "●LX3 S_SILL 판넬조건표_REV.3_241007.xlsx": "LX3 S_SILL",
}

# 2026-08-31 보류 해제. NX5 SIDE 932행 전수 확인 → 파일 전체가 ms, 혼재 아님.
NX5_FILES = {
    "_보류_NX5/NX5 DASH 용접조건표 260818 1차조건수정본.xlsx": "NX5 DASH",
    "_보류_NX5/NX5 SIDE_메인_용접조건표_260820_최종본.xlsx": "NX5 SIDE",
}

# CN8 원본 엑셀 후보(있으면 CSV 대신 이걸 쓴다). 폴더 어디에 두든 찾도록 여러 경로 시도.
CN8_XLSX_CANDIDATES = [
    "CN8/CN8_QTR_용접조건표_REV.2._251015.xlsx",
    "CN8_QTR_용접조건표_REV.2._251015.xlsx",
]
CN8_CSV = "CN8/1_CN8_실제조건_시간cyc.csv"


def backup_db():
    """재시딩 직전 백업. 2026-09-01 MariaDB로 옮기면서 파일 복사 -> DB 덤프로 바꿨다
    (SQLite 때는 usage.db를 shutil.copy2 하면 됐지만 DB 서버는 그럴 수 없다)."""
    try:
        db.dump_backup()
    except Exception as e:      # noqa: BLE001
        print(f"[경고] 백업 실패: {e}")
        if input("백업 없이 계속할까요? [y/N]: ").strip().lower() != "y":
            raise SystemExit("중단했습니다.")


def seed_xlsx(source_dir, files):
    """조건표 엑셀을 읽어 통전 전체 + 스퀴즈까지 저장."""
    total = 0
    stats = {"판넬": 0, "본통전없음": 0, "이상치": 0}
    samples = []

    for fn, label in files.items():
        path = os.path.join(source_dir, fn)
        if not os.path.exists(path):
            print(f"  [못 찾음] {fn}")
            continue
        n = 0
        for r in lc.read_legacy(path):
            panels = [{"material": m, "thickness": t}
                      for (_pn, m, t) in r["panels"] if m and t is not None]
            if not (2 <= len(panels) <= 4):
                stats["판넬"] += 1
                continue

            p = list(r["pulses"]) + [(None, None)] * 4
            raw = [(c, to_cycles(t)) for c, t in p[:4]]
            # 통전 수는 "원본 시트가 몇 통전을 지정했나"이므로 정리 전에 센다.
            n_pulse = sum(1 for c, t in raw if c is not None or t is not None)
            pulses = [sane_pulse(c, t) for c, t in raw]

            # 본통전(2통전)은 반드시 있어야 한다 - 학습 타깃이라서.
            cur2, t2 = pulses[1]
            if cur2 is None or t2 is None:
                stats["본통전없음"] += 1
                continue
            if not (0 < cur2 <= MAX_CURRENT) or not (0 < t2 <= MAX_CYCLES):
                stats["이상치"] += 1
                if len(samples) < 8:
                    samples.append((label, r.get("타점"), cur2, t2))
                continue

            db.insert_record(
                panels,
                current=cur2, time_cy=t2, force=r.get("가압력"),
                squeeze=to_cycles(r.get("스퀴즈")),
                cur1=pulses[0][0], time1=pulses[0][1],
                cur3=pulses[2][0], time3=pulses[2][1],
                cur4=pulses[3][0], time4=pulses[3][1],
                pulse_count=n_pulse,
                hold_time=to_cycles(r.get("유지시간")),
                turns_ratio=r.get("건수비"),
                source="실측", drawing=label,
            )
            n += 1
        print(f"  {label:22s} {n:5d}건")
        total += n

    print(f"\n  소계 {total}건")
    for k, v in stats.items():
        if v:
            print(f"    제외 - {k}: {v}건")
    for s in samples:
        print(f"      이상치 예: {s[0]} 타점={s[1]} 전류={s[2]} 시간={s[3]}CY")
    return total


def seed_cn8_csv(csv_path):
    """CN8 파생 CSV 폴백. 개별 판두께가 없어서 thk1~4는 NULL로 둔다.
    (원본 엑셀이 있으면 seed_xlsx로 처리되므로 여기 올 일이 없다.)"""
    if not os.path.exists(csv_path):
        print(f"  [못 찾음] {csv_path}")
        return 0
    with open(csv_path, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))

    conn = db.get_conn()
    n = 0
    now = datetime.datetime.utcnow().isoformat(timespec="seconds") + "Z"
    try:
        for r in rows:
            mats = sorted(m.strip() for m in r["재질전체"].split(" + ") if m.strip())[:4]
            if len(mats) < 2:
                continue
            slots = mats + [None] * (4 - len(mats))
            for _ in range(int(r["타점수"])):
                conn.execute(
                    """INSERT INTO `records`
                       (`mat1`,`thk1`,`mat2`,`thk2`,`mat3`,`thk3`,`mat4`,`thk4`,
                        `panel_count`,`total_thk`,`min_thk`,`current`,`time_cy`,`force`,
                        `pulse_count`,`source`,`user_name`,`drawing`,`created_at`)
                       VALUES (?,NULL,?,NULL,?,NULL,?,NULL,?,?,?,?,?,?,?,?,?,?,?)""",
                    (slots[0], slots[1], slots[2], slots[3],
                     int(r["겹수"]), float(r["합계두께"]), float(r["판두께"]),
                     float(r["전류"]), to_cycles(float(r["시간"])),
                     float(r["가압력"]) if r.get("가압력") else None,
                     2, "실측", None, f"CN8_{r['시트']}", now),
                )
                n += 1
        conn.commit()
    finally:
        conn.close()
    print(f"  CN8(CSV 폴백)         {n:5d}건  ⚠️ 개별 판두께 없음 - 원본 엑셀 권장")
    return n


def find_cn8_xlsx(source_dir):
    for rel in CN8_XLSX_CANDIDATES:
        p = os.path.join(source_dir, rel)
        if os.path.exists(p):
            return rel
    return None


def main():
    ap = argparse.ArgumentParser(description="usage.db를 처음부터 다시 채우는 통합 시딩")
    ap.add_argument("--source", required=True, help="'용접조건표_통합' 폴더 경로")
    ap.add_argument("--exclude-nx5", action="store_true",
                    help="NX5 2개를 뺀다(기본은 포함 - 2026-08-31 보류 해제됨)")
    ap.add_argument("--exclude-cn8", action="store_true", help="CN8을 뺀다")
    args = ap.parse_args()

    if not os.path.isdir(args.source):
        print(f"폴더를 찾을 수 없습니다: {args.source}")
        sys.exit(1)

    db.init_db()
    backup_db()
    before = db.count_records()
    print(f"\n시작 전 records: {before}건")
    print(f"시간 단위: 값 >= {MS_THRESHOLD:.0f} 이면 ms로 보고 /{MS_PER_CYCLE:.4f} 하여 사이클로 통일\n")

    files = dict(CORE_FILES)
    print("=== 1) 핵심 조건표 12개 ===")
    seed_xlsx(args.source, files)

    if not args.exclude_cn8:
        print("\n=== 2) CN8 ===")
        rel = find_cn8_xlsx(args.source)
        if rel:
            seed_xlsx(args.source, {rel: "CN8 QTR"})
        else:
            print("  원본 엑셀을 못 찾아 파생 CSV로 폴백합니다.")
            print(f"  (원본을 {CN8_XLSX_CANDIDATES[0]} 에 두면 판두께까지 들어갑니다)")
            seed_cn8_csv(os.path.join(args.source, CN8_CSV))

    if not args.exclude_nx5:
        print("\n=== 3) NX5 (2026-08-31 보류 해제) ===")
        seed_xlsx(args.source, NX5_FILES)

    after = db.count_records()
    print(f"\n=== 완료: {before}건 -> {after}건 (신규 {after - before}건) ===")
    print("서버를 재시작한 뒤 POST /retrain 하면 새 모델에 반영됩니다.")


if __name__ == "__main__":
    main()
