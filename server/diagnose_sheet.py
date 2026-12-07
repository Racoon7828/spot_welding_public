# -*- coding: utf-8 -*-
"""새 조건표를 시딩하기 전에 자동으로 진단한다.

2026-08-31 신규. 만든 이유: 새 조건표가 올 때마다 사람이 엑셀을 열어 열 위치를
확인하고, 값 범위를 보고 단위를 판단하고, 이상치를 눈으로 찾는 작업을 반복했다.
실제로 겪은 것들 - NX5는 열이 한 칸 밀려 있었고, PE DR은 전류/시간 열이 뒤바뀌어
있었고, 어떤 파일은 ms 어떤 파일은 사이클이었고, '83*N' 문자열 때문에 704행이
조용히 버려지고 있었다. 전부 값만 보면 자동으로 판정되는 것들이다.

사용법:
    python diagnose_sheet.py "경로/새조건표.xlsx"
    python diagnose_sheet.py "경로/용접조건표_통합"      # 폴더면 안의 xlsx 전부
    python diagnose_sheet.py ... --verbose               # 시트별 상세

리포트만 하고 DB는 건드리지 않는다. 읽기 전용.
"""
from __future__ import annotations
import argparse
import glob
import os
import sys
import warnings
from collections import Counter, defaultdict

warnings.filterwarnings("ignore")

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'condition_engine'))

import legacy_converter as lc   # noqa: E402

# reseed_all.py와 같은 기준을 쓴다 - 진단 결과와 실제 시딩 결과가 어긋나면 안 된다.
try:
    from reseed_all import to_cycles, MS_THRESHOLD, MAX_CURRENT, MAX_CYCLES
except Exception:
    MS_PER_CYCLE = 1000.0 / 60.0
    MS_THRESHOLD, MAX_CURRENT, MAX_CYCLES = 50.0, 20.0, 200.0
    def to_cycles(v):
        if v is None:
            return None
        try:
            f = float(v)
        except (TypeError, ValueError):
            return None
        return round(f / MS_PER_CYCLE, 2) if f >= MS_THRESHOLD else round(f, 2)

# 물리적으로 말이 되는 범위(사이클 환산 후). 벗어나면 사람이 봐야 한다.
SANE = {
    "전류": (5.0, 15.0),      # kA. 예열 6 / 본통전 8~10 이 정상
    "시간": (2.0, 60.0),      # CY
    "가압력": (100.0, 600.0),  # kgf
}


def judge_unit(vals):
    """값 분포만 보고 ms인지 사이클인지 판정. 파일이 아니라 값으로 본다 -
    같은 NX5 안에서도 DASH는 사이클, SIDE는 ms였다."""
    v = [x for x in vals if isinstance(x, (int, float)) and x > 0]
    if not v:
        return "판정불가", 0, 0
    ms = sum(1 for x in v if x >= MS_THRESHOLD)
    cy = len(v) - ms
    if ms and cy:
        return "혼재", ms, cy
    return ("밀리초(ms)" if ms else "사이클(CY)"), ms, cy


def scan_file(path, verbose=False):
    name = os.path.basename(path)
    print(f"\n{'='*74}\n■ {name}\n{'='*74}")
    try:
        rows = lc.read_legacy(path)
    except Exception as e:
        print(f"  ✗ 파싱 실패: {e}")
        return None

    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    fmts = Counter()
    for ws in wb.worksheets:
        try:
            fmts[lc.detect_format(ws)] += 1
        except Exception:
            fmts["판별실패"] += 1
    wb.close()
    print(f"  시트 {sum(fmts.values())}개 · 양식 {dict(fmts)}")
    print(f"  타점 행 {len(rows)}개")

    # ── 통전별 원본 값 수집 ────────────────────────────────────────
    raw_cur = defaultdict(list)
    raw_tim = defaultdict(list)
    sq, force, hold = [], [], []
    for r in rows:
        for i, (c, t) in enumerate(list(r["pulses"])[:4], start=1):
            if c is not None:
                raw_cur[i].append(c)
            if t is not None:
                raw_tim[i].append(t)
        for lst, key in ((sq, "스퀴즈"), (force, "가압력"), (hold, "유지시간")):
            v = r.get(key)
            if v is not None:
                lst.append(v)

    print(f"\n  {'항목':<10s} {'건수':>5s}  {'원본 범위':>16s}  {'단위 판정':<12s} {'환산 후(CY)':>14s}")
    print(f"  {'-'*68}")
    warns = []
    for i in sorted(set(raw_cur) | set(raw_tim)):
        if raw_cur[i]:
            v = raw_cur[i]
            lo, hi = min(v), max(v)
            flag = "" if SANE["전류"][0] <= lo and hi <= SANE["전류"][1] else "  ⚠"
            if flag:
                warns.append((f"{i}통전 전류", lo, hi,
                              "20kA 초과 - 전류/시간 열이 뒤바뀐 것으로 의심" if hi > MAX_CURRENT
                              else "정상 범위(5~15kA) 밖"))
            print(f"  {i}통전 전류  {len(v):5d}  {lo:7.1f} ~ {hi:6.1f}  {'(kA)':<12s}{flag}")
        if raw_tim[i]:
            v = raw_tim[i]
            u, nms, ncy = judge_unit(v)
            conv = [to_cycles(x) for x in v]
            conv = [x for x in conv if x is not None]
            extra = f"  (ms {nms} / CY {ncy})" if u == "혼재" else ""
            flag = ""
            if conv and not (SANE["시간"][0] <= min(conv) and max(conv) <= SANE["시간"][1]):
                flag = "  ⚠"
                warns.append((f"{i}통전 시간", min(conv), max(conv), "환산 후에도 정상 범위(2~60CY) 밖"))
            print(f"  {i}통전 시간  {len(v):5d}  {min(v):7.1f} ~ {max(v):6.1f}  {u:<12s}"
                  f"{min(conv):6.1f} ~ {max(conv):5.1f}{flag}{extra}")
    for lst, label, key in ((sq, "스퀴즈", "시간"), (hold, "유지시간", "시간"), (force, "가압력", "가압력")):
        if not lst:
            continue
        if key == "시간":
            u, _, _ = judge_unit(lst)
            conv = [to_cycles(x) for x in lst if to_cycles(x) is not None]
            print(f"  {label:<9s}  {len(lst):5d}  {min(lst):7.1f} ~ {max(lst):6.1f}  {u:<12s}"
                  f"{min(conv):6.1f} ~ {max(conv):5.1f}")
        else:
            lo, hi = min(lst), max(lst)
            flag = "" if SANE["가압력"][0] <= lo and hi <= SANE["가압력"][1] else "  ⚠"
            print(f"  {label:<9s}  {len(lst):5d}  {lo:7.1f} ~ {hi:6.1f}  {'(kgf)':<12s}{flag}")

    # ── 실제로 몇 건이 들어갈지 (reseed_all.py와 같은 규칙) ────────
    ok = 0
    drop = Counter()
    for r in rows:
        panels = [p for p in r["panels"] if p[1] and p[2] is not None]
        if not (2 <= len(panels) <= 4):
            drop["판넬 2~4장 아님"] += 1
            continue
        p = list(r["pulses"]) + [(None, None)] * 4
        cur2, t2 = p[1][0], to_cycles(p[1][1])
        if cur2 is None or t2 is None:
            drop["본통전(2통전) 값 없음"] += 1
            continue
        if not (0 < cur2 <= MAX_CURRENT) or not (0 < t2 <= MAX_CYCLES):
            drop["이상치 가드"] += 1
            continue
        ok += 1

    print(f"\n  ▶ 시딩 예상: {ok}건 / 타점 {len(rows)}행")
    for k, v in drop.most_common():
        print(f"      제외 {k}: {v}건")

    if warns:
        print(f"\n  ⚠ 확인 필요 {len(warns)}건")
        for label, lo, hi, why in warns:
            print(f"      {label}: {lo}~{hi} — {why}")

    if not warns and ok > 0:
        verdict = "✅ 시딩 가능"
    elif ok == 0:
        verdict = "❌ 들어갈 데이터 없음 - 원본 확인 필요"
    else:
        verdict = "⚠️ 시딩은 되나 위 경고 확인 후 진행"
    print(f"\n  판정: {verdict}")
    return {"file": name, "rows": len(rows), "ok": ok, "warns": len(warns)}


def main():
    ap = argparse.ArgumentParser(description="조건표 시딩 전 자동 진단 (읽기 전용)")
    ap.add_argument("target", help="xlsx 파일 또는 폴더")
    ap.add_argument("--verbose", action="store_true")
    a = ap.parse_args()

    if os.path.isdir(a.target):
        files = sorted(glob.glob(os.path.join(a.target, "*.xlsx")))
        files = [f for f in files if not os.path.basename(f).startswith("~$")]
    else:
        files = [a.target]
    if not files:
        print("xlsx를 찾지 못했습니다."); sys.exit(1)

    print(f"진단 대상 {len(files)}개")
    print(f"기준: 시간 값 >= {MS_THRESHOLD:.0f} 이면 ms로 보고 사이클로 환산 / "
          f"전류 {MAX_CURRENT:.0f}kA 초과는 열 뒤바뀜 의심")
    res = [r for r in (scan_file(f, a.verbose) for f in files) if r]

    print(f"\n{'='*74}\n■ 요약\n{'='*74}")
    print(f"  {'파일':<44s} {'타점':>6s} {'시딩':>6s} {'경고':>5s}")
    for r in res:
        print(f"  {r['file'][:44]:<44s} {r['rows']:6d} {r['ok']:6d} {r['warns']:5d}")
    print(f"  {'-'*66}")
    print(f"  {'합계':<44s} {sum(r['rows'] for r in res):6d} {sum(r['ok'] for r in res):6d} "
          f"{sum(r['warns'] for r in res):5d}")


if __name__ == "__main__":
    main()
