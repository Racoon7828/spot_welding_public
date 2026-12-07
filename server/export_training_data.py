# -*- coding: utf-8 -*-
"""학습 데이터(records 테이블의 '실측' 전량)를 CSV로 내보낸다.

용도(2026-09-04, 도경님 요청): 아진이 조건표를 외주 업체에 맡기는데, 우리가
쌓은 데이터로 그 업체가 쓴 규칙(공식)을 역추정할 수 있는지 보는 분석용.
컨테이너(클라우드) 쪽에서는 실제 MariaDB에 접근할 수 없어서, 여기서 CSV로
뽑아 옮긴 다음 그쪽에서 분석한다.

db.fetch_trainable()과 완전히 같은 행을 그대로 내보낸다(재학습에 쓰는 것과
동일한 필터: source='실측', current/time_cy 둘 다 있는 행만) - 분석 결과가
지금 서버가 실제로 학습하는 데이터와 어긋나지 않게 하기 위함.

사용법:
    python export_training_data.py [출력경로]
    (출력경로 생략시 이 스크립트와 같은 폴더에 training_export.csv로 저장 -
     저장소 안이라 다음 분석 때 그대로 집어갈 수 있다. *.csv는 .gitignore에
     이미 있어서 실수로 커밋될 걱정은 없다.)
"""
import csv
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import db


def main():
    out_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "training_export.csv")

    rows = db.fetch_trainable()
    if not rows:
        print("내보낼 데이터가 없습니다(실측 행 0건) - DB 연결/데이터를 확인하세요.")
        return 1

    fieldnames = list(rows[0].keys())
    with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    print(f"{len(rows)}건 내보냄 -> {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
