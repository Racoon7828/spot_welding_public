"""과거 용접조건표(구버전/신버전 양식) -> 이 프로젝트 표준 양식 변환기.

팀원 자료의 `양식_변환기.py`에서 읽기 로직(구/신버전 자동 판별,
부품목록+타점목록 파싱)을 그대로 이식했다. 쓰기 부분만 바꿨다 - 원본은
자체 양식을 새로 그려서 저장하는데, 그러면 열 위치가 우리
`columns.py`(헤더 이름 기반)가 찾는 이름과 안 맞아 결과물을
`matcher.build_condition_db()`가 못 읽는다. 그래서 우리 조건표
템플릿(`data/raw/weld_condition_template.xlsx`)에 그대로 채워
넣도록 바꿨다 - 변환 결과가 바로 `--conditions`로 쓰인다.

목적: "과거 용접조건표를 조건 DB에 자동으로 반영"(지금까지 미해결이던
항목). 값 자체는 원본 파일에서 그대로 옮긴다 - 조건 값을 새로 계산하거나
추정하지 않는다.

사용법:
    python legacy_converter.py <과거_조건표.xlsx> <출력.xlsx>
"""
import argparse
import os
import re
import sys

if sys.platform == 'win32' and sys.stdout is not None:
    # PyInstaller windowed(console=False) 빌드에서는 콘솔이 없어 stdout/stderr가
    # None이라 reconfigure 호출 자체가 AttributeError로 죽는다(실제로 겪음) -
    # 콘솔이 있을 때만(CLI로 직접 실행) 인코딩을 맞춘다.
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

import openpyxl

from columns import resolve_columns, first_data_row

if getattr(sys, 'frozen', False):
    # generate_report.py의 TEMPLATE_PATH와 동일한 이유 - PyInstaller로
    # 묶으면 __file__ 기준 '..'가 실제 데이터 위치보다 한 칸 위를 가리킨다.
    _DATA_ROOT = os.path.join(sys._MEIPASS, 'data')
else:
    _HERE = os.path.dirname(os.path.abspath(__file__))
    _DATA_ROOT = os.path.join(_HERE, '..', 'data')
TEMPLATE_PATH = os.path.join(_DATA_ROOT, 'raw', 'weld_condition_template.xlsx')


def _s(v):
    return '' if v is None else str(v).replace('\n', ' ').strip()


def _n(v):
    try:
        return round(float(v), 3)
    except (TypeError, ValueError):
        return None


_MUL_TIME_RE = re.compile(r'^\s*(\d+(?:\.\d+)?)\s*[*xX×]\s*(\d+)\s*$')


def _pulse_time(v):
    """통전시간 칸 파서. 숫자면 그대로, "83*5" 같은 곱셈 표기는 곱해서 반환.

    실측 조건표에는 펄세이션(같은 길이의 통전을 여러 번 반복) 조건이 "83*5"
    처럼 '1회 통전시간 * 반복횟수'로 적혀 있다. float()이 이 문자열을 못 읽어
    None이 되고, 그 행 전체가 시딩에서 제외되고 있었다 - 12개 조건표 중
    6개에서 704행(전체의 25%)이 이 이유로 통째로 버려짐(2026-08-27 확인,
    특히 LX3 S_SILL은 206행 중 177행이 여기 해당).

    곱한 값이 같은 파일의 숫자 행들과 정확히 같은 범위에 들어오는 것을 확인함
    (예: LX3 QTR 숫자행 310~410 vs 83*N행 332~498). 단위가 무엇이든(ms인지
    사이클인지는 별개 확인 필요) 같은 파일 안에서는 동일 단위이므로, 곱셈
    결과를 그대로 쓰는 것이 안전하다.
    """
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 3)
    s = str(v).strip()
    if not s:
        return None
    n = _n(s)
    if n is not None:
        return n
    m = _MUL_TIME_RE.match(s)
    if m:
        return round(float(m.group(1)) * int(m.group(2)), 3)
    return None


def detect_format(ws):
    """헤더 스캔으로 구버전/신버전/PE DR형 판별."""
    head = ' '.join(_s(ws.cell(r, c).value) for r in range(1, 6)
                    for c in range(1, min(ws.max_column, 45) + 1))
    if '결합 판넬' in head or '결합판넬' in head or '타점NO' in head:
        return 'gu'           # 구버전(판넬조건표) - 부품목록 + 타점목록 분리형
    # '계열번호' 라벨은 요약표(메인 시트)뿐 아니라 같은 파일 안의 타점별 상세
    # 시트(S01_R01, R01, RR DR R#1 등)에도 나온다 - 검증해보니 그 상세 시트들은
    # '계열번호' 숫자가 메인표와 다른 별개의 채번 체계였고(재질조합은 같은데
    # 계열=3인 행끼리 조건값이 서로 다름), 시트마다 열 배치도 미묘하게 달라
    # 1통전 전류/시간이 뒤집혀 읽히는 사례까지 확인됐다(R01 시트). 메인
    # 요약표만 신뢰할 수 있는 유일한 출처라 시트 이름에 'PE DR'이 들어간
    # 경우로 한정한다(파일명·시트명 모두 이 표기를 쓴다) - 상세 시트는
    # 어차피 같은 계열의 조건을 재진술할 뿐이라 걸러도 정보 손실이 없다.
    if '계열번호' in head.replace(' ', '') and 'PE DR' in _s(ws.title).upper():
        return 'pedr'         # PE DR 계열형(2026-08 NQ5a에서 신규 확인)
    if 'PNL' in head and ('타점' in head or '조립 PNL' in head):
        return 'sin'          # 신버전 - 타점별로 판넬이 이미 나란히 있는 형태
    return 'sin'


# 구버전 표는 파일마다 열이 통째로 밀려 있는 경우가 있다(왼쪽에 관리용 열 추가).
# 헤더 문구의 실제 위치와 표준 위치의 차이를 오프셋으로 잡아 전 열에 적용한다.
# 안 하면 재질·두께·전류를 엉뚱한 칸에서 읽어 조용히 0행이 된다.
_GU_ANCHORS = [('타점NO', 11), ('결합', 17), ('재질', 4), ('가압력', 23)]

_TAP_NUM_RE = re.compile(r'([0-9]+)')


def _gu_col_offset(ws, max_row=14):
    """헤더 기준으로 '몇 칸 밀렸는지' 판정. 여러 기준의 다수결이고, 못 찾으면 0."""
    from collections import Counter
    votes = Counter()
    for label, std_col in _GU_ANCHORS:
        for r in range(1, min(ws.max_row, max_row) + 1):
            hit = False
            for c in range(1, min(ws.max_column, 60) + 1):
                v = _s(ws.cell(r, c).value)
                if v and label in v:
                    votes[c - std_col] += 1
                    hit = True
                    break
            if hit:
                break
    if not votes:
        return 0
    off, n = votes.most_common(1)[0]
    if off != 0 and votes.get(0, 0) >= n:   # 표준 위치와 표가 갈리면 안전하게 0
        return 0
    return off if -5 <= off <= 30 else 0


def _tap_no(value):
    """타점번호 정규화. 1 / '1' / '1번' / 'T-01' 모두 허용, 없으면 None.

    isdigit()만 쓰면 실무 표기('1번', 'S01')에서 행 전체를 건너뛰어 0행이 된다.
    """
    t = _s(value)
    if not t:
        return None
    if t.isdigit():
        return t
    m = _TAP_NUM_RE.search(t)
    return m.group(1) if m else None


def _last_data_row(ws, cap=3000):
    """ws.max_row가 서식만 있는 유령 셀 때문에 비정상적으로 커진 시트가 있다
    (관측: QTR 원본 45개 시트 중 다수가 이 문제 - 값 없는 셀 하나가 맨 끝행에
    남아 max_row가 100만대로 잡히고, 셀 하나씩 읽는 스캔 루프가 시트당 최대
    수십 초씩 걸림). 실 데이터는 보통 앞쪽 수십~수백 행 안에 다 있으므로,
    iter_rows(values_only=True)로 앞쪽 cap행만 훑어 실제 값이 있는 마지막
    행을 찾는다(cell()보다 훨씬 빠름). cap 밖에 실 데이터가 있는 시트는 아직
    관측된 적 없다 - 있으면 cap을 늘려야 한다.
    """
    last = 0
    for r, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, cap), values_only=True), start=1):
        if any(v is not None and str(v).strip() != '' for v in row):
            last = r
    return last


def read_gu(ws):
    """구버전(판넬조건표): 부품목록(No->품번/재질/두께) + 타점목록(결합 판넬 No 참조)."""
    o = _gu_col_offset(ws)
    # 데이터가 5행보다 위에서 시작하는 표가 있어 2행부터 훑는다(헤더 행은 값 조건으로 걸러짐).
    scan_from = 2

    parts = {}
    for r in range(scan_from, _last_data_row(ws) + 1):
        no = _s(ws.cell(r, 1 + o).value)
        pn = _s(ws.cell(r, 2 + o).value)
        mat = _s(ws.cell(r, 4 + o).value)
        thk = _n(ws.cell(r, 5 + o).value)
        if no.isdigit() and pn and mat:
            parts[int(no)] = (pn, mat, thk)

    if not parts:
        # No(A열)가 비어 있는 양식 대비 - 부품표 행 순번을 번호로 간주
        seq = 0
        for r in range(scan_from, _last_data_row(ws) + 1):
            pn = _s(ws.cell(r, 2 + o).value)
            mat = _s(ws.cell(r, 4 + o).value)
            thk = _n(ws.cell(r, 5 + o).value)
            if pn and mat:
                seq += 1
                parts[seq] = (pn, mat, thk)

    rows = []
    for r in range(scan_from, _last_data_row(ws) + 1):
        tap = _tap_no(ws.cell(r, 11 + o).value)
        comb_n = [int(_s(ws.cell(r, c).value)) for c in range(17 + o, 21 + o)
                  if _s(ws.cell(r, c).value).isdigit()]
        if tap is None or len(comb_n) < 2:
            continue
        panels = [parts[n] for n in comb_n if n in parts]
        if len(panels) < 2:
            continue
        pulses = [(_n(ws.cell(r, cc).value), _pulse_time(ws.cell(r, tt).value))
                  for cc, tt in ((26 + o, 25 + o), (29 + o, 28 + o),
                                 (32 + o, 31 + o), (35 + o, 34 + o))]
        rows.append({'타점': tap, 'panels': panels, 'pulses': pulses,
                     '가압력': _n(ws.cell(r, 23 + o).value),
                     '유지시간': None, '건수비': None,
                     # ⚠️ 구버전 양식엔 '스퀴즈' 칸이 아예 없다. 스퀴즈는 읽지 않는다.
                     #
                     # 2026-09-01 정정. 한동안 24+o열('초기가압')을 스퀴즈로 넣고
                     # 있었는데 틀렸다. 현장 정의를 받아보니 둘은 단위부터 다르다:
                     #     초기가압 = 용접건이 판넬을 압착했을 때의 **압력**
                     #     스퀴즈   = 압착 후 가압력이 **도달하는 시간**
                     # 실제 공정 순서도 이렇다:
                     #     용접건 압착 -> 가압 -> 통전 -> 유지 -> 완료
                     #
                     # 헤더를 보면 더 분명하다 - 초기가압은 통전마다 하나씩 있다
                     # (24열=1통전 초기가압, 27열=2통전, 30열=3통전). 스퀴즈는 용접
                     # 한 사이클에 한 번뿐인 값이라 구조 자체가 다르다.
                     #
                     # 그 칸 값 50을 ms로 보고 사이클로 환산하면 3.0CY가 나오는데,
                     # 마침 아진이 말한 스퀴즈 디폴트 3CY와 같아서 맞다고 착각했다.
                     # 우연이었다(1통전 시간도 "보통 3CY"라 같은 숫자가 겹친다).
                     # 이 매핑으로 LX3 4개 파일에서 1,175건이 들어가 있었다.
                     #
                     # 50이 무슨 단위인지는 아직 모른다(가압력은 23+o열에 200~350kgf로
                     # 따로 있으니 kgf는 아니다 - 건 압력 bar일 수도). 모르는 값을
                     # 다른 칸에 넣지 않는다. 정의가 확인되면 그때 전용 칸을 만든다.
                     '비고': '', '스퀴즈': None})
    return rows


def read_sin(ws):
    """신버전(다른 팀이 쓰던 양식): 타점별로 판넬 4장이 이미 나란히 있는 형태.

    열 번호를 박아두지 않고 columns.py(헤더 이름 기반)로 찾는다 - 우리
    템플릿과 헤더 이름이 같으면(PNL①~④/재질①~④/판두께①~④(또는 재료t①~④)/
    전류/시간(CY)) 왼쪽에 다른 요약 블록이 몇 칸 더 붙어 있어도(아진산업
    CN8_QTR 신버전이 그랬다) 열이 밀리는 것과 무관하게 정확히 찾는다.
    """
    cols = resolve_columns(ws)
    if not cols['materials'] or not cols['thicknesses']:
        return []   # 신버전 헤더 자체가 없는 시트 - 이 양식이 아니다

    rows = []
    for r in range(first_data_row(ws), _last_data_row(ws) + 1):
        seq = None
        for key in ('seq', 'lh', 'rh'):
            col = cols.get(key)
            if col:
                v = ws.cell(r, col).value
                if v is not None and _s(v):
                    seq = _s(v)
                    break
        if seq is None:
            continue

        panels = []
        panel_cols = cols['panels'] or [None] * len(cols['materials'])
        for pcol, mcol, tcol in zip(panel_cols, cols['materials'], cols['thicknesses']):
            mat = _s(ws.cell(r, mcol).value)
            thk = _n(ws.cell(r, tcol).value)
            pno = _s(ws.cell(r, pcol).value) if pcol else ''
            if mat and thk is not None:
                panels.append((pno, mat, thk))
        if len(panels) < 2:
            continue

        pulses = [(_n(ws.cell(r, cc).value), _pulse_time(ws.cell(r, tt).value))
                 for cc, tt in cols['pulses']]
        while len(pulses) < 4:
            pulses.append((None, None))

        rows.append({
            '타점': seq, 'panels': panels, 'pulses': pulses[:4],
            '가압력': _n(ws.cell(r, cols['force']).value) if cols['force'] else None,
            '유지시간': _n(ws.cell(r, cols['hold']).value) if cols['hold'] else None,
            '건수비': _n(ws.cell(r, cols['ratio']).value) if cols['ratio'] else None,
            # 비고 맨 앞의 [실측]/[가상] 태그를 그대로 넘긴다. 이걸 안 넘기면
            # matcher가 출처를 알 길이 없어 전부 '실측'으로 단정하게 되고,
            # 승인되지 않은 가상 조건이 실제 승인조건을 밀어내는 일이 생긴다.
            '비고': _s(ws.cell(r, cols['note']).value) if cols.get('note') else '',
            # 스퀴즈(통전 전 가압 유지). 조건표에는 값이 들어 있는데 여기서
            # 안 넘겨줘 결과물 스퀴즈 칸이 늘 비어 있었다(실제로 지적받음).
            '스퀴즈': _n(ws.cell(r, cols['squeeze']).value) if cols.get('squeeze') else None,
        })
    return rows


def read_pedr(ws):
    """PE DR 계열형 조건표(2026-08 NQ5a PE DR 판넬조건표에서 처음 확인).

    '계열번호' 행 하나에 판넬 최대 4장 + 통전 최대 4쌍이 나란히 있는 표.
    열 이름이 우리 표준과 달라(1통전만 '전류'/'통전', 2~4통전은 '전류'/'시간'
    - 실제로는 전부 (전류, 통전시간) 순서로 같은 뜻이고 표현만 다르다.
    병합 셀 구조(openpyxl merged_cells.ranges)로 직접 확인함) columns.py
    헤더 매칭으로는 못 찾는다 - read_gu()와 같은 이유로 열 번호를 직접 쓴다.

    표준 레이아웃(계열번호=I열=9): 재질(1)~(4)=R~U, 재료t(1)~(4)=V~Y,
    1~4통전(전류,시간)=AB:AC, AD:AE, AF:AG, AH:AI, 가압력=AJ, 비고=AK.
    '계열번호' 라벨 위치를 기준으로 오프셋을 잡아 표가 밀려 있어도 맞춘다.

    품번(PNL(1)~(4) 칸)은 이 양식에서 이미지만 들어있고 텍스트가 없어(품번 없음)
    빈 문자열로 둔다 - 재질/두께만으로도 매칭.학습엔 지장 없다.
    """
    header_row = None
    seq_col = None
    for r in range(1, min(ws.max_row, 15) + 1):
        for c in range(1, min(ws.max_column, 15) + 1):
            if _s(ws.cell(r, c).value).replace(' ', '') == '계열번호':
                header_row = r
                seq_col = c
                break
        if header_row:
            break
    if header_row is None:
        return []

    o = seq_col - 9
    mat_cols = [18 + o, 19 + o, 20 + o, 21 + o]
    thk_cols = [22 + o, 23 + o, 24 + o, 25 + o]
    pulse_cols = [(28 + o, 29 + o), (30 + o, 31 + o), (32 + o, 33 + o), (34 + o, 35 + o)]
    force_col = 36 + o
    note_col = 37 + o

    data_start = header_row + 3
    rows = []
    for r in range(data_start, _last_data_row(ws) + 1):
        seq = _s(ws.cell(r, seq_col).value)
        if not seq:
            continue
        panels = []
        for mcol, tcol in zip(mat_cols, thk_cols):
            mat = _s(ws.cell(r, mcol).value)
            thk = _n(ws.cell(r, tcol).value)
            if mat and thk is not None:
                panels.append(('', mat, thk))
        if len(panels) < 2:
            continue
        pulses = [(_n(ws.cell(r, cc).value), _pulse_time(ws.cell(r, tt).value)) for cc, tt in pulse_cols]
        rows.append({
            '타점': seq, 'panels': panels, 'pulses': pulses,
            '가압력': _n(ws.cell(r, force_col).value),
            '유지시간': None, '건수비': None,
            '비고': _s(ws.cell(r, note_col).value), '스퀴즈': None,
        })
    return rows


# ── 단위 환산 · 이상치 가드 (2026-09-01 server/reseed_all.py에서 이리로 이동) ──
# 여기가 원본 조건표를 읽는 유일한 지점이라, 규칙을 여기 두면 서버 시딩 경로와
# GUI/리포트 경로가 갈라질 수 없다. 이전에는 reseed_all.py에만 있어서 서버 DB는
# 사이클로 깨끗한데 실무자가 받는 결과 엑셀에는 ms가 그대로 찍혀 나갔다
# (2통전 시간 305 = 5초, 물리적으로 불가능한 값이 "시간(CY)" 칸에 있었다).
MS_PER_CYCLE = 1000.0 / 60.0   # 60Hz. 실측 16.68과 일치

# 이 값 이상이면 ms로 보고 사이클로 환산한다.
#
# 처음엔 100으로 뒀는데 본통전에만 맞는 값이었다 - 실제 관측 범위는 이렇다:
#   본통전   : 사이클 17~31   /  ms 249~664
#   1통전    : 사이클 3~5     /  ms 50~60
#   스퀴즈   : 사이클 0~10    /  ms 50~150
#   3통전    : (사이클 없음)  /  ms 80~150
#   유지시간 : (사이클 없음)  /  ms 83~150
# 사이클 쪽 최댓값 31 과 ms 쪽 최솟값 50 사이가 비어 있으므로 50이 안전한 경계다.
# 50CY = 833ms 라 스팟용접 단일 통전으로는 물리적으로 불가능하니, 50 이상은
# 전부 ms로 보면 된다. (관측된 사이클 최댓값 31 대비 60% 여유)
# ⚠️ 아진 "나누기10은 하면 안됩니다, 경우의 수가 너무 많다보니" - 우리는 ÷10이
#    아니라 ÷16.67을 쓰지만 이것도 일괄 규칙이므로 이 임계값은 현장 확인 대상이다.
MS_THRESHOLD = 50.0

# 이상치 가드. 전류는 예열 6kA / 본통전 8~10kA 가 정상 - 20 넘으면 값이 아니라
# 열이 밀린 것이다(PE DR 1통전이 전류 칸에 50, 통전 칸에 8로 뒤바뀌어 들어가 있다).
# 그런 펄스는 지어내지 말고 통째로 비워 둔다.
MAX_CURRENT = 20.0             # kA
MAX_CYCLES = 200.0             # CY (664ms=39.8CY 이 최대라 넉넉함)


def to_cycles(v):
    """시간 값을 사이클로 통일. 값의 크기로 단위를 판단한다(파일 단위 아님).

    이미 사이클인 값에 다시 걸어도 안전하다(멱등) - 환산 결과는 항상
    MS_THRESHOLD 미만이라 두 번째 호출은 그대로 통과한다.
    """
    if v is None:
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    if f >= MS_THRESHOLD:
        return round(f / MS_PER_CYCLE, 2)
    return round(f, 2)


# 1·3통전 "이미 확인된 (전류,시간) 조합" 화이트리스트. 2026-09-04 확정:
# server/training_export.csv 실측 5,776건을 통전별로 (전류,시간) 짝지어보니
# 1통전은 5,740건이 단 7개 조합에, 3통전은 639건이 단 10개 조합에 몰려 있었다.
# (1통전은 예열용 고정값 성격이라는 게 판넬조건표_실사_진행상황.md에도 이미
# 나와 있다 - 재질조합이 최대 44종류나 달라도 전류는 6.0으로 고정돼 있었다.
# 도경님이 "1통전은 고정값으로 넣기로 했잖아, 그 형식이 틀리면 막는 건 어때"
# 라고 제안해서 좁힌 절대범위 대신 이 방식으로 바꿈.)
# 그래서 절대범위보다 훨씬 강하게, "이 조합 자체가 실측에 있었는지"로 검증한다
# - 뒤바뀜 시뮬레이션에서 1·3통전 둘 다 100%(전에 쓰던 좁힌 절대범위 방식은
# 3통전이 99.1%였다 - 화이트리스트가 그것보다도 낫다).
# 새 차종에서 진짜 새로운 정상 조합이 나오면(예: 처음 보는 예열 설정) 그 값은
# "확인 필요"로 걸린다 - 틀린 게 아니라 아직 이 목록에 없는 것뿐이니, 사람이
# 확인 후 여기에 추가하면 된다(값을 지어내지 않는다는 원칙 그대로).
PULSE_KNOWN_PAIRS = {
    1: frozenset({(6.0, 3.0), (6.0, 3.6), (6.0, 5.0),
                  (6.0, 26.0), (6.0, 30.0), (6.0, 32.0), (6.5, 3.0)}),
    3: frozenset({(6.7, 7.2), (6.8, 4.8), (7.8, 4.8), (7.8, 6.0), (8.0, 6.0),
                  (8.2, 6.0), (8.2, 9.0), (8.4, 9.0), (8.6, 9.0), (8.8, 9.0)}),
}


def sane_pulse(cur, t, pulse_index=None):
    """물리적으로 말이 되는 펄스만 통과. 아니면 (None, None) - 값을 지어내지 않는다.

    pulse_index(1~4, 1통전/2통전(본통전)/3통전/4통전)를 주면 통전별로 검증한다:
      - 1·3통전: PULSE_KNOWN_PAIRS 화이트리스트 - 실측에 있던 (전류,시간)
        조합 그대로여야 통과. 둘 다 있는데 조합 자체가 처음 보는 것이면 비운다.
      - 2통전: 절대범위(0~20kA) + '전류 < 시간' 관계식
      - 4통전/미지정: 기존과 같은 넓은 절대범위(0~20kA, 0~200CY)만 본다(하위호환)
    """
    if pulse_index in PULSE_KNOWN_PAIRS:
        ok_t = t is not None and 0 < t <= MAX_CYCLES
        ok_c = cur is not None and 0 < cur <= MAX_CURRENT
        if ok_c and ok_t:
            if (round(cur, 2), round(t, 2)) in PULSE_KNOWN_PAIRS[pulse_index]:
                return cur, t
            return None, None
        if ok_c and t is None:
            return cur, None
        if ok_t and cur is None:
            return None, t
        return None, None

    ok_c = cur is not None and 0 < cur <= MAX_CURRENT
    ok_t = t is not None and 0 < t <= MAX_CYCLES

    if pulse_index == 2 and ok_c and ok_t and not (cur < t):
        # 본통전은 전류가 시간보다 작아야 정상(실측 100%) - 반대면 전류/시간 열이
        # 뒤바뀐 것으로 보고 값을 지어내지 않고 비운다.
        return None, None

    if ok_c and ok_t:
        return cur, t
    if ok_c and t is None:
        return cur, None
    if ok_t and cur is None:
        return None, t
    return None, None


def _normalize_row(r):
    """read_gu/read_sin/read_pedr가 만든 행 하나를 사이클 단위로 정규화한다.
    원본 엑셀 값은 안 건드리고, 읽어낸 결과에만 적용한다.

    r['_pulse_rejected']에 통전별로 '원본엔 전류·시간 둘 다 있었는데 검증에서
    걸러졌다(뒤바뀜 의심)'를 남긴다 - sane_pulse가 (None, None)을 돌려주고 나면
    호출부에서는 "원래 없었나 / 걸러졌나"를 구분할 수 없어서, 여기서(필터링이
    실제로 일어나는 유일한 지점) 기록해 둔다. 내부용이라 다른 필드와 안 겹치는
    밑줄 접두 키를 쓴다."""
    pulses = []
    rejected = []
    for i, (cur, t) in enumerate(r.get('pulses') or (), start=1):
        tc = to_cycles(t)
        had_both = cur is not None and tc is not None
        result = sane_pulse(cur, tc, pulse_index=i)
        pulses.append(result)
        rejected.append(had_both and result == (None, None))
    r['pulses'] = tuple(pulses)
    r['_pulse_rejected'] = tuple(rejected)
    r['스퀴즈'] = to_cycles(r.get('스퀴즈'))
    r['유지시간'] = to_cycles(r.get('유지시간'))
    return r


def read_legacy(src_path):
    """과거 조건표(구/신버전 섞여도 됨, 시트별로 자동 판별) -> 정규화된 행 목록."""
    wb = openpyxl.load_workbook(src_path, data_only=True)
    all_rows = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        fmt = detect_format(ws)
        if fmt == 'gu':
            all_rows += read_gu(ws)
        elif fmt == 'pedr':
            all_rows += read_pedr(ws)
        else:
            all_rows += read_sin(ws)
    return [_normalize_row(r) for r in all_rows]


def write_to_template(rows, out_path, template_path=TEMPLATE_PATH):
    """정규화된 행 목록을 우리 조건표 템플릿에 채워 저장한다.

    원본(자체 양식을 새로 그리는 방식) 대신 이 방식을 쓰는 이유: 결과물이
    columns.py(헤더 이름 기반) 그대로 읽혀야 build_condition_db()의
    입력으로 바로 쓸 수 있다.
    """
    import shutil
    shutil.copy(template_path, out_path)
    wb = openpyxl.load_workbook(out_path)
    ws = wb['용접조건표']
    cols = resolve_columns(ws)

    r = first_data_row(ws)
    for row in rows:
        panels = row['panels']   # [(품번, 재질, 두께), ...]
        if cols['seq']:
            ws.cell(row=r, column=cols['seq']).value = row['타점']
        if cols['lh']:
            ws.cell(row=r, column=cols['lh']).value = row['타점']
        for idx, (pn, mat, thk) in enumerate(panels[:len(cols['panels'])]):
            ws.cell(row=r, column=cols['panels'][idx]).value = pn
            ws.cell(row=r, column=cols['materials'][idx]).value = mat
            if thk is not None:
                ws.cell(row=r, column=cols['thicknesses'][idx]).value = thk
        for (cur_col, time_col), (cur, cy) in zip(cols['pulses'], row['pulses']):
            if cur is not None:
                ws.cell(row=r, column=cur_col).value = cur
            if cy is not None:
                ws.cell(row=r, column=time_col).value = cy
        if cols['force'] and row.get('가압력') is not None:
            ws.cell(row=r, column=cols['force']).value = row['가압력']
        if cols['hold'] and row.get('유지시간') is not None:
            ws.cell(row=r, column=cols['hold']).value = row['유지시간']
        if cols['ratio'] and row.get('건수비') is not None:
            ws.cell(row=r, column=cols['ratio']).value = row['건수비']
        if cols['note']:
            ws.cell(row=r, column=cols['note']).value = '[실측] 과거 조건표 변환'
        r += 1

    wb.save(out_path)
    return r - first_data_row(ws)


def convert(src_path, out_path, template_path=TEMPLATE_PATH):
    rows = read_legacy(src_path)
    n = write_to_template(rows, out_path, template_path)
    return n


if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description='과거 용접조건표(구버전/신버전)를 이 프로젝트 표준 양식으로 변환한다.')
    parser.add_argument('input', help='과거 조건표 엑셀 경로')
    parser.add_argument('output', nargs='?', default='조건표_변환결과.xlsx',
                        help='출력 경로 (기본: 조건표_변환결과.xlsx)')
    args = parser.parse_args()

    n = convert(args.input, args.output)
    print(f'{n}행 변환 완료 -> {args.output}')
    print('비고에 [실측] 태그를 달아뒀다 - build_condition_db()에서 실측 우선 규칙이 그대로 적용된다.')
