# -*- coding: utf-8 -*-
"""과거 용접 조건표 더미 6종 생성 — 실무에서 어떤 조건표가 올지 모른다.

팀 표준 양식(spot welding template.xlsx)을 바탕으로, RENAME(REINF SIDE OTR)
도면의 실제 판넬 조합을 써서 6가지 상황을 만든다.

  1_전체_한시트    도면의 조건을 전부 담고 한 시트에만 있음
  2_전체_다시트    같은 내용을 여러 시트로 쪼갬
  3_미포함        도면과 아무 상관 없는 조합만 있음
  4_절반          도면 조합의 절반만 있음
  5_위치이동      1번과 내용은 같고 표가 5행·8행 등에서 시작(위/왼쪽에 여백)
  6_조건중복      같은 재질·두께 조합인데 용접조건이 여러 개

사용:
    python tests/과거조건표_더미생성.py <출력폴더>
"""
import csv
import collections
import os
import sys

import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
ENGINE = os.path.dirname(HERE)
sys.path.insert(0, ENGINE)

# 팀 표준 양식의 열 배치 (spot welding template.xlsx 기준)
COL = {
    'process': 1, 'seq': 2, 'lh': 3, 'rh': 4,
    'panels': [5, 6, 7, 8],
    'materials': [9, 10, 11, 12],
    'thicknesses': [13, 14, 15, 16],
    'subtotal': 17, 'squeeze': 18,
    'pulses': [(19, 20), (21, 22), (23, 24), (25, 26)],
    'force': 27, 'hold': 28, 'ratio': 29, 'note': 30,
}
LAST_COL = 36


def write_header(ws, row0=1, col0=1):
    """표 헤더를 (row0, col0) 을 좌상단으로 놓고 그린다."""
    def put(r, c, v):
        ws.cell(row=row0 + r - 1, column=col0 + c - 1, value=v)

    put(1, 1, '■ 용접조건표 (자동화 템플릿)')
    for c, label in ((1, '공정'), (2, '타점\n순서'), (3, '계열'), (5, '조립 PNL 이미지'),
                     (9, '조립 PNL 재질'), (13, '조립 PNL 판두께'), (17, '소계'),
                     (18, '스퀴즈'), (19, '용접조건'), (27, '가압력'), (28, '유지시간'),
                     (29, '권수비'), (30, '비고'), (31, '용접 조건'), (32, '용접점 참조'),
                     (33, '용접점 정보'), (34, '판넬 조합\n분류 방식'), (35, '판넬 조합'),
                     (36, '겹수')):
        put(2, c, label)
    put(3, 3, 'LH')
    put(3, 4, 'RH')
    for i in range(4):
        put(3, 5 + i, f'PNL {"①②③④"[i]}')
        put(3, 9 + i, f'재질 {"①②③④"[i]}')
        put(3, 13 + i, f'판두께 {"①②③④"[i]}')
    for i in range(4):
        put(3, 19 + i * 2, f'{i + 1}통전')
        put(4, 19 + i * 2, '전류')
        put(4, 20 + i * 2, '시간(CY)')
    return row0 + 4          # 데이터 시작 행


def write_row(ws, r, col0, seq, panels, pulses, force, note, squeeze=3):
    """조건 한 줄. panels = [(품번, 재질, 두께), ...]"""
    def put(c, v):
        ws.cell(row=r, column=col0 + c - 1, value=v)

    put(3, seq)                       # 계열 LH
    for i, (pno, mat, thk) in enumerate(panels[:4]):
        put(5 + i, pno)
        put(9 + i, mat)
        put(13 + i, thk)
    put(17, round(sum(t for _, _, t in panels), 2))
    put(18, squeeze)
    for i, (cur, cy) in enumerate(pulses[:4]):
        if cur is None:
            continue
        put(19 + i * 2, cur)
        put(20 + i * 2, cy)
    put(27, force)
    put(30, note)


def load_combos(csv_path, with_counts=False):
    """추출 CSV -> [(panels, 대표 계열번호)]. with_counts면 용접점 수까지."""
    rows = list(csv.DictReader(open(csv_path, encoding='utf-8-sig')))
    by_weld = collections.OrderedDict()
    for r in rows:
        by_weld.setdefault(r['weld_name'], []).append(r)
    combos = collections.OrderedDict()
    counts = collections.Counter()
    for name, ps in by_weld.items():
        panels = [(p['part_number'], p['material'], float(p['thickness'])) for p in ps]
        key = tuple(sorted((m, t) for _, m, t in panels))
        counts[key] += 1
        if key not in combos:
            combos[key] = (panels, name.rsplit('_', 1)[-1])
    if with_counts:
        return [(v, counts[k]) for k, v in combos.items()]
    return list(combos.values())


def pick_half(csv_path):
    """용접점 수 기준으로 절반에 가장 가까운 조합 묶음을 고른다.

    조합 개수로 반을 자르면 안 된다 - 조합마다 딸린 용접점 수가 12/4/54/42
    처럼 크게 다르므로, 앞에서 3개를 자르면 용접점 기준으로는 20%가 된다
    (실제로 그렇게 만들었다가 "절반이 아닌데?" 소리를 들었다). 조합 순서만
    바뀌어도 결과가 출렁여 테스트로 못 쓴다.

    큰 조합부터 넣어 보며 목표(전체의 절반)를 넘지 않는 선까지 담는다.
    """
    pairs = load_combos(csv_path, with_counts=True)
    total = sum(n for _, n in pairs)
    target = total / 2
    chosen, got = [], 0
    for combo, n in sorted(pairs, key=lambda x: -x[1]):
        if got + n <= target:
            chosen.append(combo)
            got += n
    return chosen, got, total


def _cond(i):
    """조합 순번으로 조건값을 만든다(가상). 조합마다 다르게."""
    return ([(round(6.5 + i * 0.4, 1), 10 + i), (round(9.0 + i * 0.3, 1), 20 + i),
             (None, None), (None, None)],
            200 + i * 20)


def make(path, sheets):
    """sheets = [(시트이름, row0, col0, [(계열, panels, pulses, force, note), ...])]"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, row0, col0, rows in sheets:
        ws = wb.create_sheet(title[:31])
        r = write_header(ws, row0, col0)
        for seq, panels, pulses, force, note in rows:
            write_row(ws, r, col0, seq, panels, pulses, force, note)
            r += 1
    wb.save(path)
    wb.close()
    return path


def build_all(out_dir, csv_path):
    os.makedirs(out_dir, exist_ok=True)
    combos = load_combos(csv_path)
    made = []

    def entries(subset, tag='[가상]'):
        out = []
        for i, (panels, seq) in enumerate(subset):
            pulses, force = _cond(i)
            out.append((seq, panels, pulses, force, f'{tag} 조합{i + 1}'))
        return out

    # 1) 전체 포함, 한 시트
    made.append(make(os.path.join(out_dir, '1_전체_한시트.xlsx'),
                     [('RENAME', 1, 1, entries(combos))]))

    # 2) 전체 포함, 여러 시트로 쪼갬
    third = max(1, len(combos) // 3 + 1)
    chunks = [combos[i:i + third] for i in range(0, len(combos), third)]
    made.append(make(os.path.join(out_dir, '2_전체_다시트.xlsx'),
                     [(f'RENAME_{i + 1}', 1, 1, entries(c)) for i, c in enumerate(chunks)]))

    # 3) 도면 조건이 하나도 없음 - 있지도 않은 재질/두께로만 채운다
    fake = [([('ZZ000', 'XXNONE1', 9.9), ('ZZ001', 'XXNONE2', 8.8)], '9001'),
            ([('ZZ002', 'XXNONE3', 7.7), ('ZZ003', 'XXNONE4', 6.6)], '9002')]
    made.append(make(os.path.join(out_dir, '3_미포함.xlsx'),
                     [('RENAME', 1, 1, entries(fake))]))

    # 4) 절반만 포함 - 조합 개수가 아니라 용접점 수 기준으로 절반
    half, got, total = pick_half(csv_path)
    print(f'   (4_절반: 용접점 {got}/{total}점 = {got * 100 // total}%, 조합 {len(half)}/{len(combos)}개)')
    made.append(make(os.path.join(out_dir, '4_절반.xlsx'),
                     [('RENAME', 1, 1, entries(half) + entries(fake))]))

    # 5) 위치 이동 - 시트마다 시작 행/열을 다르게
    made.append(make(os.path.join(out_dir, '5_위치이동.xlsx'),
                     [('시작5행', 5, 1, entries(combos)),
                      ('시작8행_3열', 8, 3, entries(combos))]))

    # 6) 같은 조합에 조건이 여러 개 - 전류/시간/가압력을 셋 다 다르게
    dup = []
    for i, (panels, seq) in enumerate(combos):
        for k, (dc, dcy, df) in enumerate(((0, 0, 0), (2.0, 6, 60), (1.0, 3, 30))):
            pulses, force = _cond(i)
            pulses = [(round(c + dc, 1), t + dcy) if c is not None else (None, None)
                      for c, t in pulses]
            dup.append((seq, panels, pulses, force + df, f'[실측] 조합{i + 1}-{k + 1}'))
    made.append(make(os.path.join(out_dir, '6_조건중복.xlsx'),
                     [('RENAME', 1, 1, dup)]))

    return made


if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, '_과거조건표더미')
    csv_path = (sys.argv[2] if len(sys.argv) > 2
                else os.path.join(ENGINE, 'data', 'weld_points.csv'))
    for p in build_all(out, csv_path):
        print(' 생성:', p)
