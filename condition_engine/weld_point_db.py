"""① 용접점 DB - 용접번호로 어떤 판넬들을 접합하는지 조회한다.

STACK_AXIS_SCHEMA = 'v7.1'

CATIA(Macro VBA) 추출 결과 CSV(`weld_panel_result.csv`)를 읽는다.
템플릿의 `필드매핑` 시트에 정의된 스펙과 동일하다.

    weld_no, weld_name, panel_no, part_number, material, thickness, distance

**판넬 1장이 1행**이다. 용접점 하나가 판넬 3장을 접합하면 같은 weld_name으로 3행이
들어오고 panel_no가 1,2,3으로 구분된다.

    weld_no  weld_name                  panel_no  part_number  material                    thickness  distance
    1        W720_65130_SP6_GN2_0001    1         65111AA000   SPFC590 G-A (ALT SPFC590)   0.7        0
    1        W720_65130_SP6_GN2_0001    2         65151AA000   SGACC 60/60 G-A (ALT ...)   0.65       0

재질·두께가 추출 단계에서 이미 채워져 오므로 부품명 파싱은 보조 수단이다
(비어 있는 경우에만 part_master로 보완).

distance는 용접점과 판넬 Shell 사이의 최소거리다. 값이 크면 그 판넬이 실제로
접합 대상인지 의심스러우므로 검증 대상으로 표시한다.
"""
import csv
import re
from dataclasses import dataclass
from typing import Optional

from columns import _normalize_series

# 이 거리를 넘으면 판넬 판정 신뢰도가 낮다고 보고 확인 대상으로 표시한다.
# 실데이터의 distance 분포를 보고 조정해야 하는 값 (현재 추출본은 전부 0).
DISTANCE_WARN_MM = 1.0

# 용접번호 W720_65130_SP6_GN2_0001 의 맨 뒤 일련번호(0001)만 뽑는다.
# generate_report.py도 조건표 "계열" 칸에 쓸 때 이걸 그대로 가져다 쓴다 -
# 중복 정의하면 나중에 둘이 어긋날 수 있어서 여기 하나만 둔다.
# 소수점까지 포함해서 뽑는다. CATIA는 같은 파트 안에서 이름이 겹치면
# 뒤에 .1 / .2 를 자동으로 붙인다(같은 용접점을 다른 차종 폴더로 복사할 때
# 실제로 생긴다 - 71610 도면의 0187 은 COMMOM_XB000/XC000 에, 0187.1 은
# CN8N_XF000 에 있고 좌표·판넬·재질이 전부 같다).
#
# 소수점을 안 잡으면 '...0187.1' 에서 뒤의 '1' 만 남는다. 그러면
#   - 조건표에 적힌 '0187.1' 과 안 맞아 매칭 실패하고
#   - 소수점 용접점이 여러 개면 전부 '1' 로 뭉쳐서, 멀쩡한 '0001' 이
#     "계열 번호 중복"으로 같이 죽는다(실제로 겪음).
# '(2)', '(3)' 같은 인스턴스/모드뷰 접미사도 함께 포함하여 추출한다.
WELD_SEQ_RE = re.compile(r'(\d+(?:\.\d+)?(?:\s*\(\d+\))?)\s*$')


def weld_point_no(weld_name):
    """조건표 계열 칸에 들어갈 용접번호. 실제 조건표는 뒷자리 일련번호만 적는다."""
    if not weld_name:
        return None
    m = WELD_SEQ_RE.search(str(weld_name))
    return m.group(1) if m else str(weld_name)


@dataclass(frozen=True)
class PanelRow:
    """CSV 한 행 = 판넬 한 장."""
    panel_no: int
    part_number: str
    material: Optional[str]
    thickness: Optional[float]
    distance: Optional[float]
    source: str = ''   # 판정 방법: rel_surface/surface/folder/mirror/coord/none (없는 CSV면 빈 문자열)
    structure_combo: str = ''  # Type402 복수 조합 힌트: 'A+B+C | A+B+D'
    # v6: 같은 최소거리 후보를 실제 closest-point topology로 구분하기 위한
    # 선택적 메타데이터. 뒤에 추가해 기존 positional 생성 코드와 호환한다.
    support_type: str = ''
    support_rank: int = 0
    support_solutions: int = 0
    # v7: weld point -> panel closest point unit vector. 구버전 CSV는 None.
    stack_dx: Optional[float] = None
    stack_dy: Optional[float] = None
    stack_dz: Optional[float] = None

    @property
    def is_far(self) -> bool:
        return self.distance is not None and self.distance > DISTANCE_WARN_MM

    @property
    def is_rel_surface(self) -> bool:
        """REL_SURFACE(설계자가 이미 적어둔 원본)로 확정된 판넬인지.

        사양별 선택(spec_sheets.py)에서 이 여부로 "그대로 정답으로 쓸지,
        사양표로 후보를 걸러낼지"를 가른다."""
        return self.source == 'rel_surface'


@dataclass(frozen=True)
class WeldPoint:
    weld_no: str                 # 타점 순번
    weld_name: str               # 도면 용접번호 (W720_65130_SP6_GN2_0001)
    panels: tuple                # (PanelRow, ...) panel_no 순

    @property
    def has_far_panel(self) -> bool:
        return any(p.is_far for p in self.panels)


# 숫자 앞부분만 뽑는다. 두께가 "0.7T" / "0,7" / "0.7 mm" 로 오는 경우가 있다.
_NUM_RE = re.compile(r'([0-9]+(?:\.[0-9]+)?)')


def _to_float(value):
    """두께 등 실수 파싱. 0.7 / '0.7' / '0.7T' / '0,7' / '0.7mm' 모두 허용.

    float()만 쓰면 '0.7T' 에서 None이 되어 두께가 통째로 비고, 그러면
    조건 조회가 조용히 실패한다(CATIA 추출본이 실제로 T 접미를 쓴다).
    """
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    m = _NUM_RE.search(str(value).strip().replace(',', '.'))
    return float(m.group(1)) if m else None


def _to_int(value, default=0):
    """정수 파싱. panel_no 에 'A' 같은 문자가 와도 죽지 않는다."""
    if value is None:
        return default
    if isinstance(value, int):
        return value
    m = _NUM_RE.search(str(value))
    return int(float(m.group(1))) if m else default


# 한글 윈도우 엑셀은 CSV를 cp949로 저장한다. utf-8만 시도하면 크래시한다.
_ENCODINGS = ('utf-8-sig', 'cp949', 'euc-kr', 'utf-8', 'latin-1')

# 컬럼명 표기 흔들림 흡수용. 'Weld_Name' / 'WELD NAME' / '용접점명' 다 받는다.
_COL_ALIAS = {
    'weldno': 'weld_no', 'weldname': 'weld_name', 'panelno': 'panel_no',
    'partnumber': 'part_number', 'partno': 'part_number',
    'paneltype': 'source', 'reftype': 'source', 'panel_ref_type': 'source',
    '용접번호': 'weld_no', '용접점명': 'weld_name', '용접점': 'weld_name',
    '판넬번호': 'panel_no', '품번': 'part_number', '재질': 'material',
    '두께': 'thickness', '거리': 'distance', '판정방법': 'source',
    'supporttype': 'support_type', 'support_type': 'support_type',
    'supportrank': 'support_rank', 'support_rank': 'support_rank',
    'supportsolutions': 'support_solutions', 'support_solutions': 'support_solutions',
    'stackdx': 'stack_dx', 'stack_dx': 'stack_dx',
    'stackdy': 'stack_dy', 'stack_dy': 'stack_dy',
    'stackdz': 'stack_dz', 'stack_dz': 'stack_dz',
    'structurecombo': 'structure_combo', 'structure_combo': 'structure_combo',
    '구조조합': 'structure_combo',
}


def _read_text(path):
    """인코딩을 순서대로 시도해 읽힌 것으로 반환."""
    last = None
    for enc in _ENCODINGS:
        try:
            with open(path, encoding=enc, newline='') as f:
                return f.read()
        except UnicodeDecodeError as e:
            last = e
    raise UnicodeDecodeError(
        'csv', b'', 0, 1,
        f'인코딩을 판별하지 못했습니다({path}). 원인: {last}')


def _norm_col(name):
    """컬럼명 정규화: 'Weld_Name ' -> 'weld_name'."""
    if name is None:
        return ''
    key = str(name).strip().lower().replace(' ', '_').replace('-', '_')
    while '__' in key:
        key = key.replace('__', '_')
    return _COL_ALIAS.get(key, key)


def read_weld_points(csv_path: str) -> list:
    """추출 CSV -> [WeldPoint, ...]. 같은 용접점의 여러 행을 하나로 묶는다."""
    import io
    grouped = {}
    order = []

    reader = csv.DictReader(io.StringIO(_read_text(csv_path)))
    if reader.fieldnames:
        reader.fieldnames = [_norm_col(c) for c in reader.fieldnames]
    if True:
        for row in reader:
            weld_name = (row.get('weld_name') or '').strip()
            weld_no = (row.get('weld_no') or '').strip()
            key = weld_name or weld_no
            if not key:
                continue

            if key not in grouped:
                grouped[key] = {'weld_no': weld_no, 'weld_name': weld_name, 'panels': []}
                order.append(key)

            grouped[key]['panels'].append(PanelRow(
                panel_no=_to_int(row.get('panel_no'), default=len(grouped[key]['panels']) + 1),
                part_number=(row.get('part_number') or '').strip(),
                material=(row.get('material') or '').strip() or None,
                thickness=_to_float(row.get('thickness')),
                distance=_to_float(row.get('distance')),
                support_type=(row.get('support_type') or '').strip().lower(),
                support_rank=_to_int(row.get('support_rank'), default=0),
                support_solutions=_to_int(row.get('support_solutions'), default=0),
                stack_dx=_to_float(row.get('stack_dx')),
                stack_dy=_to_float(row.get('stack_dy')),
                stack_dz=_to_float(row.get('stack_dz')),
                # 판정 방법은 소문자로 통일한다. COM 추출(extraction/)은
                # 'rel_surface'로 쓰지만 CATIA 매크로가 뽑은 CSV는
                # panel_ref_type 칸에 'REL_SURFACE'(대문자)로 쓴다 - 그대로
                # 두면 is_rel_surface / _needs_spec_input이 전부 어긋나서,
                # 설계로 확정된 판넬인데도 사양표 입력이 필요하다고 나오고
                # spec_filter도 느린 거리추정 경로를 탔다.
                source=(row.get('source') or '').strip().lower(),
                structure_combo=(row.get('structure_combo') or '').strip(),
            ))

    points = []
    for key in order:
        item = grouped[key]
        points.append(WeldPoint(
            weld_no=item['weld_no'],
            weld_name=item['weld_name'],
            panels=tuple(sorted(item['panels'], key=lambda p: p.panel_no)),
        ))
    return points


def build_weld_point_index(csv_path: str) -> dict:
    """{용접번호: WeldPoint} 인덱스.

    도면 용접번호(weld_name)와 타점 순번(weld_no) 둘 다로 찾을 수 있게 등록한다.
    담당자가 실제로 입력하는 건 도면 용접번호지만, 조건표의 타점순서로 조회하고
    싶은 경우도 있어서다. 순번이 이름과 겹치는 일은 없다(형식이 다름).
    """
    index = {}
    for point in read_weld_points(csv_path):
        if point.weld_name:
            index[point.weld_name] = point
        if point.weld_no and point.weld_no not in index:
            index[point.weld_no] = point
    return index


def find_weld_point(weld_no: str, index: dict) -> Optional[WeldPoint]:
    return index.get((weld_no or '').strip())


# find_weld_point_by_series() 반환 상태
SERIES_OK = 'OK'
SERIES_NOT_FOUND = 'NOT_FOUND'
SERIES_AMBIGUOUS = 'AMBIGUOUS'


def find_weld_point_by_series(series_value, all_points) -> tuple:
    """"계열" 칸에 실무자가 적은 숫자(0001/001/01/1 등 표기가 제각각)로
    용접점을 찾는다.

    담당자는 도면 용접번호 전체나 내부 순번이 아니라 **뒷자리 일련번호만**
    적는다(실제 조건표가 그렇다) - 그래서 정확 일치(find_weld_point)로는
    못 찾는다. 모든 용접점의 weld_name 뒷자리를 같은 방식으로 정규화해서
    비교한다. 여러 개가 매칭되면(같은 뒷자리 숫자를 쓰는 용접점이 문서
    안에 여럿 있는 경우 - 추출 CSV엔 LH/RH 구분이 없어서 코드로는 못
    가른다) 하나를 임의로 고르지 않고 모호함으로 보고한다.

    반환: (점_또는_None, status). status는 SERIES_OK/SERIES_NOT_FOUND/
    SERIES_AMBIGUOUS 중 하나.
    """
    target = _normalize_series(series_value)
    if not target:
        return None, SERIES_NOT_FOUND

    matches = [p for p in all_points if _normalize_series(weld_point_no(p.weld_name)) == target]
    if not matches:
        return None, SERIES_NOT_FOUND
    if len(matches) > 1:
        return None, SERIES_AMBIGUOUS
    return matches[0], SERIES_OK
