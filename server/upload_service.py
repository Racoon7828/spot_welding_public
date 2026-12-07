# -*- coding: utf-8 -*-
"""웹으로 올린 과거 조건표를 진단하고 DB에 넣는다. 2026-09-01.

실무자가 브라우저에서 엑셀을 끌어다 놓으면:
    1) diagnose()  - 읽어보기만 하고 "이러이러하게 들어갑니다"를 돌려준다
    2) 사람이 확인
    3) commit()    - 그때 실제로 넣는다

진단 없이 바로 넣지 않는 이유는 지금까지 실제로 겪은 것들 때문이다:
  - 시간 단위가 ms인 파일과 사이클인 파일이 섞여 있었다(305 = 5초짜리 값이
    "시간(CY)" 칸에 그대로 찍혀 나갔다)
  - 전류/시간 열이 뒤바뀐 파일이 있었다(전류 50kA)
  - 수정 전 백업본이 같은 폴더에 섞여 있어 조건이 충돌했다
사람 눈을 한 번 거치면 이런 게 들어오기 전에 걸린다.

단위 환산·이상치 판정 규칙은 legacy_converter에서 가져다 쓴다 - reseed_all.py와
같은 곳을 보므로 웹 업로드와 일괄 시딩이 서로 다른 기준을 쓸 수 없다.
"""
from __future__ import annotations
import hashlib
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "condition_engine"))

import legacy_converter as lc                                   # noqa: E402
from legacy_converter import (to_cycles, sane_pulse,            # noqa: E402
                              MAX_CURRENT, MAX_CYCLES, MS_THRESHOLD)
import db                                                       # noqa: E402

# 백업본·수정 전 파일이 섞여 들어오는 걸 파일명으로 거른다
# (lookup.py의 _BACKUP_MARKERS와 같은 목적·같은 목록).
BACKUP_MARKERS = ('.backup', '_backup', '.bak', '_bak', '_old', '수정전', '_구버전')


def file_sha256(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def looks_like_backup(filename) -> bool:
    low = str(filename).lower()
    return any(m in low for m in BACKUP_MARKERS)


def suggest_drawing(filename) -> str:
    """파일명에서 차종·부위 라벨을 뽑아 제안한다. 사람이 고칠 수 있게 제안만 한다."""
    stem = os.path.splitext(os.path.basename(filename))[0]
    for ch in "●○★☆":
        stem = stem.replace(ch, "")
    return stem.strip()[:160]


def _extract(path):
    """조건표를 읽어 (넣을 행, 제외 사유별 건수, 값 통계)를 만든다.
    reseed_all.seed_xlsx와 완전히 같은 판정을 쓴다."""
    rows = lc.read_legacy(path)
    keep, stats = [], {
        "판넬 2장 미만": 0, "본통전 값 없음": 0, "본통전 이상치": 0,
        "1통전 이상치(뒤바뀜 의심)": 0, "3통전 이상치(뒤바뀜 의심)": 0,
        "본통전 뒤바뀜 의심(행 제외)": 0,
    }
    cur_vals, time_vals, sq_vals = [], [], []
    outliers = []

    for r in rows:
        panels = [{"material": m, "thickness": t}
                  for (_pn, m, t) in r["panels"] if m and t is not None]
        if not (2 <= len(panels) <= 4):
            stats["판넬 2장 미만"] += 1
            continue

        # r['pulses']는 lc.read_legacy()가 이미 통전별 규칙(sane_pulse)으로 걸러 놓은
        # 값이다 - '뒤바뀜 의심으로 걸러졌는지'는 그 시점에만 판단 가능해서
        # r['_pulse_rejected']에 남겨 둔 걸 그대로 센다(여기서 raw와 다시 비교해봐야
        # 이미 같은 값이라 구분이 안 된다).
        rejected = r.get("_pulse_rejected") or (False, False, False, False)
        if len(rejected) > 0 and rejected[0]:
            stats["1통전 이상치(뒤바뀜 의심)"] += 1
        if len(rejected) > 2 and rejected[2]:
            stats["3통전 이상치(뒤바뀜 의심)"] += 1

        p = list(r["pulses"]) + [(None, None)] * 4
        raw = [(c, to_cycles(t)) for c, t in p[:4]]
        n_pulse = sum(1 for c, t in raw if c is not None or t is not None)
        pulses = [sane_pulse(c, t, pulse_index=i + 1) for i, (c, t) in enumerate(raw)]

        cur2, t2 = pulses[1]
        if cur2 is None or t2 is None:
            if len(rejected) > 1 and rejected[1]:
                stats["본통전 뒤바뀜 의심(행 제외)"] += 1
            else:
                stats["본통전 값 없음"] += 1
            continue
        if not (0 < cur2 <= MAX_CURRENT) or not (0 < t2 <= MAX_CYCLES):
            stats["본통전 이상치"] += 1
            if len(outliers) < 5:
                outliers.append({"타점": r.get("타점"), "전류": cur2, "시간": t2})
            continue

        cur_vals.append(cur2)
        time_vals.append(t2)
        sq = to_cycles(r.get("스퀴즈"))
        if sq is not None:
            sq_vals.append(sq)

        keep.append(dict(
            panels=panels, current=cur2, time_cy=t2, force=r.get("가압력"),
            squeeze=sq, cur1=pulses[0][0], time1=pulses[0][1],
            cur3=pulses[2][0], time3=pulses[2][1],
            cur4=pulses[3][0], time4=pulses[3][1],
            pulse_count=n_pulse, hold_time=to_cycles(r.get("유지시간")),
            turns_ratio=r.get("건수비"),
        ))

    def rng(v):
        return {"min": round(min(v), 2), "max": round(max(v), 2), "n": len(v)} if v else None

    return keep, stats, {
        "전류_kA": rng(cur_vals), "시간_CY": rng(time_vals), "스퀴즈_CY": rng(sq_vals),
        "이상치_샘플": outliers, "읽은_행": len(rows),
    }


def _formats(path):
    """시트별로 어떤 양식으로 인식했는지."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    out = {}
    for ws in wb.worksheets:
        try:
            out[lc.detect_format(ws)] = out.get(lc.detect_format(ws), 0) + 1
        except Exception:      # noqa: BLE001 - 조건표가 아닌 시트가 섞여 있을 수 있다
            out["판별불가"] = out.get("판별불가", 0) + 1
    wb.close()
    return out


def diagnose(path, original_filename=None):
    """넣기 전에 읽어보기만 한다. 아무것도 저장하지 않는다.

    반환 dict의 `ok`가 False면 그대로 넣으면 안 되는 파일이다.
    `warnings`는 넣어도 되지만 사람이 보고 판단해야 하는 것들."""
    name = original_filename or os.path.basename(path)
    result = {"filename": name, "ok": False, "errors": [], "warnings": [],
              "drawing": suggest_drawing(name)}

    result["sha256"] = sha = file_sha256(path)

    dup = db.find_seeded_by_hash(sha)
    if dup:
        result["errors"].append(
            f"이미 올라간 파일입니다 - {dup['uploaded_at'][:10]}에 "
            f"'{dup['drawing']}'(으)로 {dup['n_rows']}건 들어갔습니다. "
            f"내용이 완전히 같아서 다시 넣으면 데이터가 두 배가 됩니다.")
        return result

    if looks_like_backup(name):
        result["warnings"].append(
            "파일명이 백업본/수정 전 파일로 보입니다. 수정본과 같이 넣으면 "
            "같은 판넬조합에 서로 다른 조건이 생겨 '검토 필요'로 뜹니다.")

    try:
        result["양식"] = _formats(path)
        keep, stats, stat = _extract(path)
    except Exception as e:      # noqa: BLE001
        result["errors"].append(f"파일을 읽지 못했습니다: {type(e).__name__} {e}")
        return result

    result["읽은_행"] = stat["읽은_행"]
    result["들어갈_행"] = len(keep)
    result["제외"] = {k: v for k, v in stats.items() if v}
    result["값범위"] = {k: stat[k] for k in ("전류_kA", "시간_CY", "스퀴즈_CY")}
    result["이상치_샘플"] = stat["이상치_샘플"]

    if not keep:
        result["errors"].append(
            "넣을 수 있는 행이 하나도 없습니다. 조건표 양식이 다르거나 "
            "본통전(2통전) 칸이 비어 있는지 확인하세요.")
        return result

    # 단위가 제대로 환산됐는지 - 사이클 값이 상식 범위 안인지 본다
    t = stat["시간_CY"]
    if t and t["max"] > 50:
        result["warnings"].append(
            f"2통전 시간 최대가 {t['max']}CY입니다. 50CY = 0.83초라 스팟용접 "
            f"단일 통전으로는 이례적입니다 - 원본 단위를 확인하세요.")
    if t and t["min"] < 5:
        result["warnings"].append(
            f"2통전 시간 최소가 {t['min']}CY로 매우 짧습니다.")
    if stats.get("본통전 이상치"):
        result["warnings"].append(
            f"전류·시간이 뒤바뀐 것으로 보이는 행 {stats['본통전 이상치']}건은 "
            f"값을 지어내지 않고 제외했습니다.")
    if stats.get("본통전 뒤바뀜 의심(행 제외)"):
        result["warnings"].append(
            f"본통전 전류·시간이 뒤바뀐 것으로 보이는 행 {stats['본통전 뒤바뀜 의심(행 제외)']}건은 "
            f"본통전 값이 없는 것과 동일하게 행 전체를 제외했습니다(전류<시간 관계가 깨짐).")
    if stats.get("1통전 이상치(뒤바뀜 의심)"):
        result["warnings"].append(
            f"1통전 전류·시간이 뒤바뀐 것으로 보이는 행 {stats['1통전 이상치(뒤바뀜 의심)']}건은 "
            f"1통전 값만 비우고 넣었습니다(본통전이 정상이면 행 자체는 들어갑니다).")
    if stats.get("3통전 이상치(뒤바뀜 의심)"):
        result["warnings"].append(
            f"3통전 전류·시간이 뒤바뀐 것으로 보이는 행 {stats['3통전 이상치(뒤바뀜 의심)']}건은 "
            f"3통전 값만 비우고 넣었습니다(본통전이 정상이면 행 자체는 들어갑니다).")

    prev = db.find_seeded_by_drawing(result["drawing"])
    if prev:
        result["기존"] = [{"filename": p["filename"], "n_rows": p["n_rows"],
                          "uploaded_at": p["uploaded_at"][:10], "id": p["id"]}
                         for p in prev]
        result["warnings"].append(
            f"'{result['drawing']}' 이름으로 이미 {sum(p['n_rows'] for p in prev)}건이 "
            f"들어가 있습니다. 개정본이면 '기존 것 지우고 넣기'를 선택하세요.")

    result["ok"] = True
    return result


def commit(path, drawing, uploaded_by=None, replace=False, original_filename=None):
    """실제로 DB에 넣는다. diagnose()로 확인한 뒤에만 부를 것.

    replace=True면 같은 차종의 기존 '실측' 행을 먼저 지운다(개정본 교체).
    실사용 중 쌓인 '예측'/'예측확정'은 건드리지 않는다.
    한 트랜잭션으로 처리하므로 도중에 실패하면 통째로 되돌아간다."""
    name = original_filename or os.path.basename(path)
    sha = file_sha256(path)
    if db.find_seeded_by_hash(sha):
        raise ValueError("이미 올라간 파일입니다.")

    keep, stats, stat = _extract(path)
    if not keep:
        raise ValueError("넣을 수 있는 행이 없습니다.")

    note_bits = [f"읽은행 {stat['읽은_행']}"]
    if stats.get("본통전 값 없음"):
        note_bits.append(f"본통전없음 {stats['본통전 값 없음']}")
    if stats.get("본통전 이상치"):
        note_bits.append(f"이상치 {stats['본통전 이상치']}")
    if stat["시간_CY"]:
        note_bits.append(f"시간 {stat['시간_CY']['min']}~{stat['시간_CY']['max']}CY")

    db.init_db()
    conn = db.get_conn()
    try:
        removed = 0
        if replace:
            removed = db.delete_records_by_drawing(drawing, conn=conn)
        for r in keep:
            db.insert_record(
                r["panels"], current=r["current"], time_cy=r["time_cy"],
                force=r["force"], squeeze=r["squeeze"],
                cur1=r["cur1"], time1=r["time1"], cur3=r["cur3"], time3=r["time3"],
                cur4=r["cur4"], time4=r["time4"], pulse_count=r["pulse_count"],
                hold_time=r["hold_time"], turns_ratio=r["turns_ratio"],
                source="실측", user_name=uploaded_by, drawing=drawing, conn=conn)
        db.record_seeded_file(name, sha, drawing, len(keep),
                              uploaded_by=uploaded_by, note=" / ".join(note_bits),
                              conn=conn)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return {"inserted": len(keep), "removed": removed, "drawing": drawing,
            "total_records": db.count_records()}
