# -*- coding: utf-8 -*-
"""usage.db의 학습 데이터(records)와 사양표 누적분(spec_entries)을 완전히
비운다. 2026-08-27 도경님 지시("데이터베이스 한번 초기화 하자, 다시 모든
데이터를 올려야해서") - GUI 자동 로깅을 전면 중단(generate_report.py 수정
완료)한 뒤, 그동안 쌓인 데이터(pulses[0] 오염 의심분 포함)를 정리하고
처음부터 다시 시딩/누적하기 위한 것.

이 스크립트는 usage.db를 직접 파일로 여는 로컬 sqlite3 스크립트라, 도경님
컴퓨터에서 python으로 직접 실행해야 한다(디바이스 브릿지로는 sqlite 쓰기가
항상 disk I/O error로 막힘 - 그래서 Claude가 대신 실행할 수 없음).

- 테이블 구조(스키마)는 그대로 두고 안의 행만 전부 지운다(DROP 아님 -
  다음 GUI 실행/서버 재시작이 바로 정상 동작).
- model.joblib은 건드리지 않는다 - 예전 데이터로 학습된 상태로 남아있으니,
  다시 데이터를 채우고 나서 /retrain을 한 번 호출해야 새 모델이 된다(그
  전까지는 서버가 옛 모델로 예측을 계속 내놓을 수 있음 - 로깅은 이미 꺼져
  있으니 그 예측이 다시 DB를 오염시키진 않는다).
- 실행 전 usage.db를 통째로 타임스탬프 백업한다(되돌릴 필요 있으면 그 파일로
  복원).

사용법:
    python reset_db.py            # 계획만 보여주고 y 입력 받음
    python reset_db.py --yes      # 확인 없이 바로 실행(스크립트/배치용)
"""
from __future__ import annotations
import argparse
import sys
import time

import db  # 같은 폴더의 server/db.py - DB_PATH를 그대로 가져다 씀


def main():
    ap = argparse.ArgumentParser(description="usage.db의 records/spec_entries를 전부 비움(스키마는 유지)")
    ap.add_argument("--yes", action="store_true", help="확인 프롬프트 없이 바로 실행")
    args = ap.parse_args()

    # 2026-09-01: SQLite 파일 대신 MariaDB를 본다.
    db.init_db()          # 테이블이 아직 없으면 만들어 둔다(비우기 전에 필요)
    conn = db.get_conn()
    try:
        n_records = conn.execute("SELECT COUNT(*) AS n FROM `records`").fetchone()["n"]
        n_specs = conn.execute("SELECT COUNT(*) AS n FROM `spec_entries`").fetchone()["n"]
        has_spec_table = True
    finally:
        conn.close()

    print(f"대상 DB: {db.describe_target()}")
    print(f"현재 records(실측/예측 이력): {n_records}건")
    if has_spec_table:
        print(f"현재 spec_entries(사양표 누적): {n_specs}건")
    else:
        print("spec_entries 테이블 없음 (서버 재시작 전이면 정상)")
    print()
    print("이 스크립트는 위 두 테이블의 내용을 전부 삭제합니다(스키마는 유지).")
    print("model.joblib(학습된 모델 파일)은 건드리지 않습니다 - 데이터를 다시")
    print("채운 뒤 /retrain을 한 번 호출해야 새 모델로 갱신됩니다.")
    print()

    if not args.yes:
        ans = input("진행할까요? (백업 자동 생성됨) [y/N]: ").strip().lower()
        if ans != "y":
            print("취소했습니다. 아무것도 지우지 않았습니다.")
            return

    db.dump_backup()      # 파일 복사 대신 DB 덤프(JSON)로 백업

    conn = db.get_conn()
    try:
        # TRUNCATE는 AUTO_INCREMENT까지 1로 되돌린다(SQLite에서 sqlite_sequence를
        # 지우던 것과 같은 효과). VACUUM에 해당하는 작업은 InnoDB에선 불필요.
        conn.execute("TRUNCATE TABLE `records`")
        conn.execute("TRUNCATE TABLE `spec_entries`")
        conn.commit()
        after_records = conn.execute("SELECT COUNT(*) AS n FROM `records`").fetchone()["n"]
        after_specs = conn.execute("SELECT COUNT(*) AS n FROM `spec_entries`").fetchone()["n"]
    finally:
        conn.close()

    print()
    print(f"완료 - records: {n_records} -> {after_records}건, spec_entries: {n_specs} -> {after_specs}건")
    print("이제 조건표/사양표를 처음부터 다시 시딩·누적하면 됩니다.")


if __name__ == "__main__":
    main()
