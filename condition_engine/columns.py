"""용접조건표 열 위치를 헤더 이름으로 찾는다.

열 번호를 코드에 박아두면 양식이 바뀔 때마다 여러 파일을 고쳐야 하고,
조용히 엉뚱한 열을 읽는 사고가 난다. 실제로 R열이 겹수 -> 스퀴즈로 바뀌고
겹수가 뒤로 밀린 적이 있다. 그래서 헤더를 읽어 이름으로 찾는다.

양식이 또 바뀌어도 헤더 이름만 같으면 코드는 그대로 돌아간다. 행 위치도
가정하지 않는다 - 실제로 표 전체가 통째로 아래/오른쪽으로 밀려있는 시트를
봤다(헤더가 2~4행이 아니라 6~8행부터 시작). 위쪽 HEADER_SCAN_ROWS줄을 전부
훑어서 라벨이 어디 있든 찾고, 라벨을 찾은 가장 아래 행을 헤더 끝으로 본다.
"""
import re

HEADER_SCAN_ROWS = 30   # 헤더가 이 범위 안에는 있다고 본다

# 헤더에 적히는 이름 (공백/줄바꿈 무시하고 비교)
L_PROCESS = '공정'
L_SEQ = '타점순서'
L_LH = 'LH'
L_RH = 'RH'
L_SUBTOTAL = '소계'
L_SQUEEZE = '스퀴즈'
L_PANEL_COUNT = '겹수'
L_FORCE = '가압력'
L_HOLD = '유지시간'
L_RATIO = '건수비'
L_COMBO = '판넬조합'
L_NOTE = '비고'
L_WELD_INFO = '용접점 정보'
# 비고에 문장으로 섞여 있던 것을 실무자가 걸러 볼 수 있게 독립 열로 뺀 것들.
# 팀 표준 양식(spot welding template.xlsx)의 AE열 이름이 "용접 조건"이다.
# 그런데 _norm()이 공백을 지우므로 통전 묶음 헤더 "용접조건"(S열, 전류/
# 시간(CY)를 덮는 병합 칸)과 같은 이름이 된다 - 그냥 찾으면 S열이 잡힌다.
# 그래서 이 칸만은 "권수비 오른쪽"이라는 위치 조건을 함께 본다.
L_COND_STATUS = '용접 조건'          # 일치 / 검토 필요 / 미확인
L_COND_REF = '용접점 참조'           # 조건을 가져온 출처(실측·가상 + 참조 용접번호)
L_PANEL_METHOD = '판넬 조합 분류 방식'  # REL SURFACE / 사양표-거리기반 / 사양표 입력 필수
L_CURRENT = '전류'
L_TIME = '시간(CY)'
L_THICKNESS = '판두께'

# 같은 값을 다른 이름으로 쓰는 실제 조건표들 (아진산업 제공 CN8_QTR 신버전 등).
# 새 별칭이 또 나오면 여기에 추가하면 된다 - 매칭 로직은 그대로.
L_COMBO_ALIASES = (L_COMBO, '조합')
L_THICKNESS_ALIASES = (L_THICKNESS, '재료t')
# NQ5a PE DR 판넬조건표: 1/3/4통전 칸은 "통전", 2통전 칸만 "시간"으로 적혀
# 있다("시간(CY)"가 하나도 없음) - 그래서 시간열을 하나도 못 찾아 펄스가
# 통째로 빈 리스트가 되고, 그 결과 행 전체가 스킵됐다(실제로 겪음).
L_TIME_ALIASES = (L_TIME, '통전', '시간')
# 같은 파일: 타점순서/LH/RH 칸이 없고 그냥 행 번호를 "NO"라고만 적어 온다 -
# 이게 없으면 read_sin()이 각 행을 식별할 열을 하나도 못 찾아 행 전체를
# 스킵한다.
L_SEQ_ALIASES = (L_SEQ, 'NO')
# 실제 템플릿(REINF SIDE OTR 등)엔 "건수비"가 아니라 "권수비"로 적혀 있다 -
# 표기가 비슷해 그동안 못 찾고 있었다(실제로 겪음).
L_RATIO_ALIASES = (L_RATIO, '권수비')


def _norm(value):
    return re.sub(r'\s+', '', str(value)) if value is not None else ''


def _known_labels():
    """헤더 끝 행을 판단할 때 쓰는, 우리가 실제로 아는 라벨 전체 집합.

    _scan()이 훑는 범위(위쪽 30줄) 안에 데이터가 이미 시작돼 있을 수 있다
    (헤더가 짧은 표라면). 아무 텍스트나 "라벨"로 치면 데이터 셀의 문자열
    (재질명 등)까지 헤더로 오인해 first_data_row가 데이터 구간까지
    밀려버린다 - 그래서 우리가 실제로 찾는 라벨 이름과 일치할 때만
    "여기가 헤더"로 카운트한다.
    """
    labels = {L_PROCESS, L_LH, L_RH, L_SUBTOTAL, L_SQUEEZE, L_PANEL_COUNT,
              L_FORCE, L_HOLD, L_NOTE, L_WELD_INFO, L_CURRENT}
    labels.update(L_COMBO_ALIASES)
    labels.update(L_THICKNESS_ALIASES)
    labels.update(L_RATIO_ALIASES)
    labels.update(L_TIME_ALIASES)
    labels.update(L_SEQ_ALIASES)
    for prefix in ('PNL', '재질') + L_THICKNESS_ALIASES:
        for mark in '①②③④':
            labels.add(f'{prefix}{mark}')
    return {_norm(label) for label in labels}


def _scan(ws):
    """위쪽 HEADER_SCAN_ROWS줄을 훑어 {정규화된 이름: [열번호, ...]}와
    (우리가 아는 라벨 기준으로) 헤더가 끝나는 행 번호를 같이 돌려준다."""
    found = {}
    last_header_row = 0
    known = _known_labels()
    scan_rows = min(ws.max_row, HEADER_SCAN_ROWS)
    for row in range(1, scan_rows + 1):
        for col in range(1, ws.max_column + 1):
            name = _norm(ws.cell(row=row, column=col).value)
            if name:
                found.setdefault(name, []).append(col)
                if name in known:
                    last_header_row = max(last_header_row, row)
    return found, last_header_row


def _first(found, label, default=None):
    cols = found.get(_norm(label))
    return cols[0] if cols else default


def _after(found, label, anchor, default=None):
    """anchor 열보다 오른쪽에 있는 첫 매치. 이름이 같은 칸이 두 군데 있을 때 쓴다.

    팀 표준 양식은 전류/시간을 덮는 묶음 헤더가 "용접조건"이고, 우리가 채우는
    판정 칸이 "용접 조건"이다 - _norm()이 공백을 지우면 둘이 같아져서 그냥
    찾으면 왼쪽(묶음 헤더)이 잡힌다. 우리가 채우는 칸은 항상 권수비 오른쪽에
    있으므로 그 조건으로 가려낸다.
    """
    cols = found.get(_norm(label))
    if not cols:
        return default
    if anchor:
        right = [c for c in cols if c > anchor]
        # 앵커 오른쪽에 없으면 "우리 칸은 아직 없다"로 본다. 왼쪽에 있는 건
        # 이름만 같은 다른 칸(전류/시간을 덮는 "용접조건" 묶음 헤더)이다 -
        # 그걸 우리 칸으로 잘못 집으면 판정값이 전류 칸에 써지거나,
        # "이미 있다"고 판단해 정작 필요한 칸을 안 만든다(실제로 겪음).
        return right[0] if right else default
    return cols[-1] if len(cols) > 1 else cols[0]


def _first_of(found, labels, default=None):
    """labels를 순서대로 시도해 먼저 매치되는 열을 돌려준다 (별칭 지원용)."""
    for label in labels:
        col = _first(found, label)
        if col is not None:
            return col
    return default


def _indexed(found, prefixes, count=4):
    """재질①~④ 처럼 번호가 붙은 열들을 순서대로 찾는다.

    prefixes에 여러 별칭을 주면(예: 판두께/재료t) 마크①에서 실제로 매치되는
    첫 번째 별칭 하나로 전체 세트를 찾는다 - 표 하나 안에서 별칭이 섞이는
    일은 없다고 보고, 표마다 어느 별칭을 쓰는지만 다르다고 가정한다.
    """
    if isinstance(prefixes, str):
        prefixes = (prefixes,)
    for prefix in prefixes:
        result = []
        for mark in '①②③④'[:count]:
            col = _first(found, f'{prefix}{mark}')
            if col is not None:
                result.append(col)
        if result:
            return result
    return []


def resolve_columns(ws) -> dict:
    """워크시트 헤더에서 열 위치를 찾아 돌려준다.

    반환 키:
        process, seq, lh, rh, subtotal, squeeze, panel_count,
        force, hold, ratio, combo, note, weld_info   -> 열 번호 (없으면 None)
        panels, materials, thicknesses    -> 열 번호 리스트
        pulses                            -> [(전류열, 시간열), ...]
        last_header_row                   -> 헤더가 끝나는 행 (first_data_row 참고용)
    """
    found, last_header_row = _scan(ws)

    panel_count_cols = found.get(_norm(L_PANEL_COUNT), [])
    subtotal = _first(found, L_SUBTOTAL)

    # 전류/시간은 1~4통전에 반복 등장하므로 짝지어 묶는다. 시간열은 표마다
    # "시간(CY)"/"통전"/"시간" 중 하나를 섞어 쓸 수 있어(L_TIME_ALIASES),
    # 별칭별로 찾은 열을 다 모아 위치 순으로 정렬한다 - 한 표 안에서 별칭이
    # 섞여도(1/3/4통전은 "통전", 2통전만 "시간") 그대로 잡힌다.
    currents = sorted(found.get(_norm(L_CURRENT), []))
    times = sorted({c for label in L_TIME_ALIASES for c in found.get(_norm(label), [])})
    pulses = [(c, t) for c, t in zip(currents, times)]

    return {
        'process': _first(found, L_PROCESS),
        'seq': _first_of(found, L_SEQ_ALIASES),
        'lh': _first(found, L_LH),
        'rh': _first(found, L_RH),
        'subtotal': subtotal,
        'squeeze': _first(found, L_SQUEEZE),
        'panel_count': panel_count_cols[0] if panel_count_cols else None,
        'force': _first(found, L_FORCE),
        'hold': _first(found, L_HOLD),
        'ratio': _first_of(found, L_RATIO_ALIASES),
        'combo': _first_of(found, L_COMBO_ALIASES),
        'note': _first(found, L_NOTE),
        'cond_status': _after(found, L_COND_STATUS, _first_of(found, L_RATIO_ALIASES)),
        'cond_ref': _first(found, L_COND_REF),
        'panel_method': _first(found, L_PANEL_METHOD),
        'weld_info': _first(found, L_WELD_INFO),
        'panels': _indexed(found, 'PNL'),
        'materials': _indexed(found, '재질'),
        'thicknesses': _indexed(found, L_THICKNESS_ALIASES),
        'pulses': pulses,
        'last_col': ws.max_column,
        'last_header_row': last_header_row,
    }


def first_data_row(ws) -> int:
    """헤더 바로 다음 행 = 첫 데이터 행.

    헤더가 실제로 몇 행에서 끝나는지 스캔해서 찾는다(고정된 행 번호를
    가정하지 않음 - 표 전체가 밀려있는 시트가 실제로 있었다). 라벨을 하나도
    못 찾으면(빈 시트 등) 예전 고정값 기준(5행)으로 안전하게 폴백한다.
    """
    _, last_header_row = _scan(ws)
    return last_header_row + 1 if last_header_row else 5


_DECIMAL_SERIES_RE = re.compile(r'^(\d+)\.(\d+)$')


def _normalize_series(value):
    """"계열" 칸 값(0001/001/01/1 등 표기가 제각각)을 비교 가능한 형태로
    정규화한다. 정수로 보이면 정수로, 아니면 앞자리 0을 뗀 문자열로 -
    그래서 어떤 표기든 같은 용접점을 가리키면 같은 값으로 수렴한다.
    None/빈 문자열은 빈 문자열 그대로 돌려준다(값 없음)."""
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    if not text:
        return ''
    if text.lstrip('-').isdigit():
        return str(int(text))
    # 0187.1 처럼 소수점이 붙은 계열(CATIA 자동 중복 이름). 엑셀이 문자열로
    # 두면 '0187.1', 숫자로 저장하면 187.1 로 와서 표기가 갈린다 - 정수부의
    # 앞자리 0만 떼어 양쪽을 같은 값으로 모은다.
    m = _DECIMAL_SERIES_RE.match(text)
    if m:
        return f'{int(m.group(1))}.{m.group(2)}'
    return text.upper()
