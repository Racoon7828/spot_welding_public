# -*- coding: utf-8 -*-
"""서버 접속 사원번호 로그 조회용 CLI.

2026-09-03에는 팀원별 API 키를 여기서 발급했지만, 2026-09-07 도경님 결정으로
그 방식을 걷어냈다(발급·복사·붙여넣기가 번거롭다는 실무 피드백 - 편의성
우선, 보안 약화 감수. §대화 2026-09-07, claude/다펄스_필터_구현_20260903.md
§6-5 참고). 이제 서버는 사원번호를 그대로 받아서 통과시키므로(검증 아님,
식별용) 발급/무효화라는 개념 자체가 없어졌다 - 이 파일은 "누가 언제 접속
했는지" 로그만 보여준다.

    python manage_keys.py list       접속한 사원번호 목록(최근 사용순)
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import db


def cmd_list(args):
    rows = db.list_employee_access()
    if not rows:
        print("아직 접속 기록이 없습니다.")
        return 0
    print(f"{'id':<4} {'사원번호':<14} {'처음 접속':<20} {'마지막 접속':<20}")
    for r in rows:
        print(f"{r['id']:<4} {str(r['employee_no']):<14} "
              f"{str(r['first_seen_at'])[:19]:<20} {str(r['last_used_at'] or '-')[:19]:<20}")
    return 0


_COMMANDS = {"list": cmd_list}


def main():
    if len(sys.argv) < 2 or sys.argv[1] not in _COMMANDS:
        print(__doc__)
        return 1
    return _COMMANDS[sys.argv[1]](sys.argv[2:]) or 0


if __name__ == "__main__":
    raise SystemExit(main())
