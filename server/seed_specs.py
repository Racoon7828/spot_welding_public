# -*- coding: utf-8 -*-
"""사양표(specification.xlsx)를 DB의 spec_entries에 넣는다. 2026-09-02.

왜 별도 스크립트인가
--------------------
조건표는 reseed_all.py가, 사양표는 지금까지 아무도 안 넣고 있었다.
GUI에 사양표를 붙여 실행하면 lookup.py가 알아서 서버로 올리긴 하는데
(server_client.upload_spec), 그러려면 누군가 GUI를 한 번 돌려야 한다.
서버만 세워 두고 사양표를 미리 채워 두려면 이 스크립트가 필요하다.

전 파일 전수 스캔 결과(2026-09-02): 사양표는 사실상 1종뿐이다.
    99000AJIN000 / 99100AJIN000 / 99200AJIN000  = REINF SIDE OTR 3사양
    부품 16종 x 3사양 = 48항목
같은 내용이 4곳에 사본으로 있고(2_입력자료, 5_코드/.../data, _GUI테스트,
_과거조건표더미/TEST), '새 폴더/specification - 기본 수정.xlsx'만 99200에서
99914·99924를 뺀 변형이다. 나머지 도면(71550-P9000, 71610-XB000,
65130AA000)의 사양표는 아직 받은 게 없다.

사용법 (서버 켜져 있어도 됨 - upsert라 안전하다):
    cd spot_welding_v3\\server
    python seed_specs.py --source "C:\\Users\\KDT58\\Desktop\\기업프로젝트 실 자료\\2_입력자료\\사양표_specification.xlsx"

    --dry-run   읽기만 하고 DB는 안 건드린다
    --purge-like "캡처"   먼저 source_file에 그 말이 든 행을 지운다
                          (OCR 테스트로 들어간 U110-EN000 24건 정리용)
"""
from __future__ import annotations
import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'condition_engine'))

import db                # noqa: E402
import spec_filter       # noqa: E402


def show(specs, title):
    print(f"\n── {title} ──")
    for assy in sorted(specs):
        parts = specs[assy]
        on = sorted(p for p, q in parts.items() if q)
        print(f"  {assy}  부품 {len(parts)}종 중 포함 {len(on)}종")
        print(f"      {', '.join(on)}")


def purge(like):
    """source_file에 특정 문자열이 든 spec_entries를 지운다."""
    conn = db.get_conn()
    try:
        rows = conn.execute(
            "SELECT `id`,`assy_no`,`part_no`,`source_file` FROM `spec_entries` "
            "WHERE `source_file` LIKE ?", (f"%{like}%",)).fetchall()
        if not rows:
            print(f"[정리] source_file에 '{like}'가 든 행이 없습니다.")
            return 0
        assys = sorted({r["assy_no"] for r in rows})
        print(f"[정리] {len(rows)}건 삭제 예정 - 사양 {assys}")
        conn.execute("DELETE FROM `spec_entries` WHERE `source_file` LIKE ?",
                     (f"%{like}%",))
        conn.commit()
        print(f"[정리] {len(rows)}건 삭제 완료")
        return len(rows)
    finally:
        conn.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True, help="사양표 xlsx 경로")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--purge-like", default=None,
                    help="넣기 전에 source_file에 이 말이 든 행을 지운다")
    a = ap.parse_args()

    if not os.path.exists(a.source):
        print(f"파일이 없습니다: {a.source}")
        return 2

    print(f"대상 DB : {db.describe_target()}")
    print(f"사양표   : {a.source}")

    # strict=True - 결과 조건표를 잘못 넣었을 때 엉뚱한 사양표를 만들지
    # 않는다(spec_filter의 '사양표 판별 가드' 참고).
    specs, reasons = spec_filter.diagnose_spec(a.source)
    if not specs:
        print("\n사양표로 읽을 수 있는 표가 없습니다. 사양표 파일이 맞는지 확인하세요.")
        for line in reasons[:10]:
            print("   -", line)
        return 1

    n_items = sum(len(v) for v in specs.values())
    show(specs, f"읽은 결과: 사양 {len(specs)}개 / 항목 {n_items}건")

    if a.dry_run:
        print("\n--dry-run: DB는 건드리지 않았습니다.")
        return 0

    db.init_db()
    before = db.count_spec_entries()
    if a.purge_like:
        purge(a.purge_like)
    n = db.upsert_spec_entries(specs, source_file=os.path.basename(a.source),
                               user_name="seed_specs")
    after = db.count_spec_entries()
    print(f"\n[저장] {n}건 upsert  (spec_entries {before} -> {after})")

    # 검증: 방금 넣은 게 그대로 다시 읽히는지
    back = db.fetch_all_specs()
    bad = []
    for assy, parts in specs.items():
        for part, qty in parts.items():
            if back.get(assy, {}).get(part) != qty:
                bad.append(f"{assy}/{part}: 넣은값 {qty} != 읽은값 "
                           f"{back.get(assy, {}).get(part)}")
    if bad:
        print(f"[검증] 불일치 {len(bad)}건 !!")
        for line in bad[:10]:
            print("   -", line)
        return 1
    print(f"[검증] {n_items}건 전부 일치. DB 전체 사양 {len(back)}개 / "
          f"{sum(len(v) for v in back.values())}건")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
