# -*- coding: utf-8 -*-
"""이미 추출된 용접점 CSV로 조건표만 생성한다 (IGES/OCC 없이).

GUI를 띄우려면 conda 환경(pythonocc-core, PySide6)이 필요하고 IGES 파일도
있어야 한다. 조건표 생성 로직만 확인하고 싶을 때는 그게 다 필요 없다 -
이미 뽑아둔 `*_weld_panel_result.csv` 하나면 된다.

사용법:
    python run_report_from_csv.py "경로\\xxx_weld_panel_result.csv"
    python run_report_from_csv.py "...csv" --spec "사양표.xlsx" --out "결과.xlsx"

조건표(과거 용접조건표)는 data/raw/condition_db/ 를 자동으로 읽는다.

⚠️ 사양표를 안 주면 결과가 비어 나올 수 있다. IGES 추출 CSV는 판넬조합을
   거리 기반으로만 잡기 때문에, 사양표로 검증되지 않은 조합은 결과에서
   조용히 빠진다(README 참고). CSV가 REL_SURFACE 기반이면 없어도 된다.
"""
from __future__ import annotations
import argparse
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "condition_engine"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv", help="용접점 CSV (*_weld_panel_result.csv)")
    ap.add_argument("--spec", default=None, help="사양표 xlsx (없으면 서버 누적분 사용)")
    ap.add_argument("--out", default=None, help="결과 xlsx 경로")
    ap.add_argument("--similar", type=float, default=0.7,
                    help="유사조건 임계값 (0~1). 0이면 유사조건 끔")
    args = ap.parse_args()

    if not os.path.exists(args.csv):
        raise SystemExit(f"CSV를 못 찾았습니다: {args.csv}")

    out = args.out or os.path.join(
        HERE, "output",
        os.path.basename(args.csv).replace("_weld_panel_result.csv", "") + "_조건표.xlsx")
    os.makedirs(os.path.dirname(out), exist_ok=True)

    import lookup as L
    from generate_report import write_report

    paths = L.default_condition_db_paths()
    print(f"과거 조건표 {len(paths)}개 자동 인식 ({L.DEFAULT_CONDITION_DB_DIR})")
    for p in paths:
        print("   -", os.path.basename(p))
    if not paths:
        raise SystemExit("조건표가 없습니다. data/raw/condition_db/ 에 xlsx를 넣으세요.")

    # 서버(팀 DB)가 붙는지 먼저 알려준다 - 안 붙으면 ML 예측이 통째로 빠진다
    import server_client
    try:
        ok = server_client.predict([("SPFC590", 1.2), ("SGACUD", 0.8)]) is not None
    except Exception:
        ok = False
    print(f"팀 서버: {'연결됨 - ML 예측 사용' if ok else '연결 안 됨 - ML 예측 없이 진행'}")

    t = time.time()
    lk = L.WeldConditionLookup(
        weld_points_csv=args.csv, part_master_csv=None,
        condition_db_xlsx=paths, spec_xlsx=args.spec,
        similar_threshold=(args.similar if args.similar > 0 else None))
    print(f"\n용접점 {len(lk.all_points)}개 읽음 ({time.time()-t:.0f}초)")
    if lk.specs:
        print(f"사양 {len(lk.specs)}종 적용")
    else:
        print("사양표 없음 - 거리 기반 조합은 결과에서 빠질 수 있습니다")

    counts = write_report(out, lookup=lk)
    print("\n=== 결과 ===")
    total = sum(counts.values())
    for k, v in counts.items():
        if v:
            print(f"   {k:22s} {v:4d}건  ({v/total*100:.0f}%)")
    if total == 0:
        print("   ★ 0건입니다. 사양표를 넣어보세요(--spec).")
        return

    # 실제로 찍힌 값을 눈으로 확인 - 단위·슬롯이 맞는지가 핵심
    import openpyxl
    from columns import resolve_columns, first_data_row
    wb = openpyxl.load_workbook(out)
    ws = wb[wb.sheetnames[0]]
    c = resolve_columns(ws)
    print(f"\n=== 첫 시트 '{ws.title}' 값 확인 (앞 5행) ===")
    print(f"{'스퀴즈':>7}{'1통전 전류':>10}{'시간':>7}{'2통전 전류':>11}{'시간':>7}{'가압력':>8}   조건상태")
    n = 0
    for r in range(first_data_row(ws), ws.max_row + 1):
        p1 = c['pulses'][0]; p2 = c['pulses'][1] if len(c['pulses']) > 1 else p1
        vals = [ws.cell(r, c['squeeze']).value if c.get('squeeze') else None,
                ws.cell(r, p1[0]).value, ws.cell(r, p1[1]).value,
                ws.cell(r, p2[0]).value, ws.cell(r, p2[1]).value,
                ws.cell(r, c['force']).value if c.get('force') else None]
        if all(v in (None, '') for v in vals):
            continue
        st = ws.cell(r, c['cond_status']).value if c.get('cond_status') else ''
        print("".join(f"{str(v if v is not None else '-'):>{w}}"
                      for v, w in zip(vals, (7, 10, 7, 11, 7, 8))) + f"   {st}")
        n += 1
        if n >= 5:
            break

    print(f"\n저장: {out}")
    print("\n확인할 것:")
    print("   · 2통전 시간이 14~40 사이인가 (300 같은 값이면 단위 미환산)")
    print("   · 2통전 전류가 20kA 이하인가 (50이면 열 밀림)")
    print("   · 1통전이 6/3, 스퀴즈가 3 근처인가")


if __name__ == "__main__":
    main()
