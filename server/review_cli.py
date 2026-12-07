# -*- coding: utf-8 -*-
"""예측확정 검토용 CLI - GET /records/unconfirmed로 대기 목록을 받아 화면에
보여주고, 담당자가 맞다고 고른 것만 POST /confirm으로 '예측확정'(가중치 1.0)으로
승격시킨다. 2026-08-26 추가(예측확정 승격 흐름 구현).

사용법:
    python server/review_cli.py
    python server/review_cli.py --server http://127.0.0.1:5000 --limit 30

승격한다고 값이 바로 바뀌는 건 아니다 - 다음 재학습(POST /retrain 또는 새벽 2시
자동 재학습)부터 그 값이 '실측'과 같은 가중치로 학습에 반영된다.
"""
from __future__ import annotations
import argparse
import json
import urllib.error
import urllib.parse
import urllib.request


def _get(base, path, params=None):
    url = base.rstrip('/') + path
    if params:
        url += '?' + urllib.parse.urlencode(params)
    with urllib.request.urlopen(url, timeout=5) as resp:
        return json.loads(resp.read().decode('utf-8'))


def _post(base, path, payload):
    url = base.rstrip('/') + path
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(url, data=data, headers={'Content-Type': 'application/json'}, method='POST')
    with urllib.request.urlopen(req, timeout=5) as resp:
        return json.loads(resp.read().decode('utf-8'))


def _format_row(r):
    panels = ' / '.join(
        f"{r[f'mat{i}']}({r[f'thk{i}']})" for i in range(1, 5) if r.get(f'mat{i}')
    )
    return (f"  [{r['id']:>5}] {panels}  ->  전류 {r.get('current')}kA / "
            f"시간 {r.get('time_cy')}cy / 가압력 {r.get('force')}  "
            f"(도면: {r.get('drawing') or '-'}, {r.get('created_at')})")


def main():
    ap = argparse.ArgumentParser(description="ML예측/유사조건 기록을 검토해서 '예측확정'으로 승격")
    ap.add_argument('--server', default='http://127.0.0.1:5000')
    ap.add_argument('--limit', type=int, default=50)
    args = ap.parse_args()

    try:
        data = _get(args.server, '/records/unconfirmed', {'limit': args.limit})
    except (urllib.error.URLError, OSError) as e:
        print(f"서버에 연결할 수 없습니다 ({args.server}): {e}")
        return

    rows = data.get('records', [])
    if not rows:
        print("확인 대기 중인 예측 기록이 없습니다.")
        return

    print(f"확인 대기 중인 예측 {len(rows)}건:\n")
    for r in rows:
        print(_format_row(r))

    print("\n맞다고 확인한 것의 번호(id)를 쉼표로 구분해서 입력하세요.")
    print("예: 12,13,15   /  전부 승격하려면: all   /  그만두려면 그냥 Enter")
    answer = input("> ").strip()
    if not answer:
        print("아무것도 승격하지 않았습니다.")
        return
    if answer.lower() == 'all':
        ids = [r['id'] for r in rows]
    else:
        try:
            ids = [int(x.strip()) for x in answer.split(',') if x.strip()]
        except ValueError:
            print("숫자만 쉼표로 구분해서 입력해주세요.")
            return

    result = _post(args.server, '/confirm', {'ids': ids})
    confirmed = result.get('confirmed', [])
    skipped = result.get('skipped', [])
    print(f"\n승격 완료: {len(confirmed)}건 {confirmed}")
    if skipped:
        print(f"건너뜀(이미 다른 상태였거나 존재하지 않는 id): {skipped}")
    print("다음 재학습(/retrain 또는 새벽 2시 자동)부터 가중치 1.0으로 반영됩니다.")


if __name__ == '__main__':
    main()
