"""1단계 규칙기반 용접조건 매칭 엔진.

동일한 재질/두께 판넬 조합이 조건 DB(용접조건표)에 이미 존재하면 그 조건을
그대로 재사용한다. 정확히 일치하는 조합이 없으면 None을 반환하여
"검토 필요" 상태로 넘긴다 (담당자 최종 확인 원칙).
"""
import os
import re
import statistics
from dataclasses import dataclass, field, replace
from decimal import Decimal, ROUND_HALF_UP
from typing import Optional
import openpyxl

from columns import resolve_columns, first_data_row

PANEL_COLS = [(5, 9, 13), (6, 10, 14), (7, 11, 15), (8, 12, 16)]   # (PNL, 재질, 판두께) 열 인덱스
PULSE_COLS = [(19, 20), (21, 22), (23, 24), (25, 26)]              # (전류, 시간) 열 인덱스
FORCE_COL = 27
NOTE_COL = 31

# 재질 표기: "SPFC590 G-A (ALT SPFC591)" - 괄호 안은 대체재(ALT)
ALT_RE = re.compile(r'\s*\(\s*ALT\b(?P<alt>[^)]*)\)', re.IGNORECASE)

# 조건 DB 행의 출처. 비고(AE열) 맨 앞 태그로 표시된다.
ORIGIN_REAL = '실측'      # 실제 승인된 조건표에서 온 값
ORIGIN_FAKE = '가상'      # 커버리지 확보용 임의 데이터 - 승인조건 아님
ORIGIN_UNKNOWN = '출처미상'   # 태그가 없는 행
ORIGIN_PREDICTED = 'ML예측'   # 팀 서버가 축적 데이터로 예측한 값 - 실측 아님, 확정 전 검토 필수


def read_origin(note):
    """비고 맨 앞의 [실측]/[가상] 태그를 읽는다.

    출처를 조건에 붙여 다니게 해야, 산출물을 보는 사람이 그 값이 실제 승인조건인지
    테스트용 임의값인지 구분할 수 있다.
    """
    text = (note or '').lstrip()
    if text.startswith(f'[{ORIGIN_REAL}]'):
        return ORIGIN_REAL
    if text.startswith(f'[{ORIGIN_FAKE}]'):
        return ORIGIN_FAKE
    return ORIGIN_UNKNOWN


@dataclass(frozen=True)
class WeldCondition:
    pulses: tuple          # ((전류, 시간(CY)), ...)
    force: float
    panel_count: int
    subtotal: float
    source_weld_no: str
    squeeze: Optional[float] = None  # 통전 전 가압 유지 시간(CY)
    alt_materials: tuple = ()        # 매칭에는 안 쓰되 참고용으로 보존
    origin: str = ORIGIN_UNKNOWN     # 실측 / 가상 / 출처미상
    source_file: str = ''             # 이 조건을 읽어온 과거 용접조건표 파일명
    # 같은 판넬조합인데 값이 다른 조건들(자기 포함). 2개 이상이면 항목별
    # 중앙값으로 확정하고 결과물에 '검토 필요'로 표시한다.
    variants: tuple = ()
    # ── 다펄스 경고 (2026-09-03 추가) ─────────────────────────────────
    # ML예측(origin=ORIGIN_PREDICTED)에서만 True가 될 수 있다. True면
    # pulses는 반드시 빈 튜플이다 - 이 조합의 2통전 전류/시간은 서버가
    # 단일통전 행으로만 학습한 값이라 다펄스 조합엔 애초에 못 준다
    # (server/ml.py의 PULSE_EXCLUDED_TARGETS 참고). 값을 지어내는 대신
    # 비워두고 pulse_note로 실무자에게 알린다 - "없는 조건 지어내지 않음"
    # 원칙 그대로다.
    pulsed: bool = False
    pulse_note: str = ''

    @property
    def is_approved(self) -> bool:
        """실제 승인조건에서 온 값인지. 가상 데이터면 그대로 쓰면 안 된다."""
        return self.origin == ORIGIN_REAL

    @property
    def needs_review(self) -> bool:
        """같은 조합에 조건이 여러 개라 항목별 중앙값으로 메운 경우.

        어느 승인조건 하나를 그대로 쓴 게 아니므로 담당자가 반드시 봐야 한다.
        """
        return len(self.variants) > 1

    @property
    def variant_sources(self) -> tuple:
        """중앙값의 근거가 된 참조 용접번호들."""
        return tuple(v.source_weld_no for v in self.variants)

    @property
    def variant_source_files(self) -> tuple:
        """중앙값의 근거가 된 과거 용접조건표 파일명들(중복 제거)."""
        names = []
        for v in self.variants:
            name = v.source_file
            if name and name not in names:
                names.append(name)
        return tuple(names)


def split_alt(material):
    """재질 표기를 (주재질, 대체재) 로 분리. ALT 표기가 없으면 대체재는 None.

        "SPFC590 G-A (ALT SPFC591)"  ->  ("SPFC590 G-A", "SPFC591")

    ALT는 자재 대체 가능 표기일 뿐 용접조건을 좌우하지 않는다(실데이터에서
    ALT만 다르고 조건은 동일함을 확인). 따라서 매칭 키에서 제외한다.
    """
    if not material:
        return material, None
    text = str(material)
    m = ALT_RE.search(text)
    if m is None:
        return text.strip(), None
    primary = ALT_RE.sub('', text).strip()
    return primary, (m.group('alt').strip() or None)


def normalize_material(material):
    """표시용 주재질 (연속 공백만 정리)."""
    primary, _ = split_alt(material)
    return re.sub(r'\s+', ' ', primary).strip() if primary else primary


# 도금/코팅 스펙 표기 - "P60/P60"(전기아연도금 편면당 60g/m2), "60/60"(같은 뜻,
# P 생략), "G-A"(용융아연도금/합금화, GA) 처럼 재질명 뒤에 붙는다. 실제 용접점
# CSV(weld_point_db.py 예시 참고: "SPFC590 G-A (ALT SPFC590)")는 이걸 늘 붙여서
# 오는데, 과거용접조건표 DB(matcher.build_condition_db, data/raw/condition_db/*.xlsx)
# 쪽 "재질" 칸은 이 도금 스펙 없이 맨 코드(SGACUD, SPFC590 등)만 적혀 있다 -
# 2026-08-25 실사용 테스트에서 전 건이 정확일치 없이 ML예측/미확인으로만 나오는
# 원인으로 발견됨(match_debug.log로 확인). 코팅 종류가 실제 용접조건(저항)에
# 영향을 주는 건 맞지만, 지금 과거조건표 DB 자체가 이 정보를 안 갖고 있어서
# 안 떼면 정확일치가 사실상 전혀 작동하지 않는다 - 그래서 "매칭 키"에서만 뗀다
# (원본 표시값 자체는 안 건드림, ALT 처리와 같은 원칙). 나중에 과거조건표 DB에
# 도금 스펙까지 갖춰지면 이 부분을 다시 검토해야 한다.
# 2026-09-02 두 군데를 고쳤다. REINF SIDE OTR 실사용에서 발견:
#   ⓐ 구분자가 슬래시만 있는 게 아니다 - 'SGAFC780DP 60-60'(하이픈)이 안 떼졌다.
#   ⓑ 수치 자릿수를 안 막아서 재질 등급을 먹었다. 'SABC1470 50/50'이
#      공백 제거 후 'SABC147050/50'이 되고, \d+ 가 '147050/50'을 통째로
#      삼켜서 'SABC'가 됐다. 같은 재질인 'SABC1470'(등급 표기만 있는 것)과
#      다른 키가 되어 정확일치가 조용히 실패했고, 등급 숫자가 사라져
#      ml._strength()가 1470MPa 초고장력강을 270MPa 연강으로 봤다.
# 도금 편면 부착량은 두세 자리(45/45, 60/60, 50/50)라 자릿수를 막으면
# 등급(590/780/980/1180/1470)을 안 건드린다. 뒤에 숫자가 더 붙으면 제외.
_COATING_SPEC_RE = re.compile(r'P?\d{2,3}\s*[/-]\s*P?\d{2,3}(?!\d)')
_COATING_GA_RE = re.compile(r'G-?A$', re.I)          # 끝에 오는 G-A/GA


def _strip_coating_spec(text):
    s = _COATING_SPEC_RE.sub('', text)
    s = _COATING_GA_RE.sub('', s)
    return s


def material_key(material):
    """매칭 키용 재질 문자열.

    ALT를 떼고 공백·대소문자를 무시한다. 실제 조건표는 사람이 입력하므로
    "SPFC590 G-A" / "SPFC590G-A" 같은 표기 흔들림이 섞이는데, 같은 재질을
    다른 것으로 취급하면 매칭이 조용히 실패한다. 도금/코팅 스펙도 같은
    이유로 뗀다 - 위 "_COATING_SPEC_RE" 설명 참고.

    ALT 표기는 괄호형("(ALT SPFC591)") 말고 접미형("SPFC590 ALT")도 쓰인다.
    split_alt()는 괄호형만 처리하므로 여기서 뒤에 남은 ALT를 한 번 더 뗀다.
    안 떼면 'SPFC590ALT' 가 되어 'SPFC590' 조건을 못 찾는다.
    """
    primary, _ = split_alt(material)
    if not primary:
        return primary
    primary = re.sub(r'\bALT\b\s*$', '', primary, flags=re.I)
    # ⚠️ 도금 스펙을 공백 제거 '전에' 뗀다. 순서가 중요하다 - 공백을 먼저
    # 지우면 'SABC1470 50/50'이 'SABC147050/50'이 되어 등급과 도금값의
    # 경계가 사라지고, 정규식이 등급까지 먹는다(위 _COATING_SPEC_RE 주석 ⓑ).
    primary = _strip_coating_spec(primary)
    return re.sub(r'\s+', '', primary).upper()


def _round_thickness(value):
    """두께를 소수 2자리로 반올림.

    파이썬 round()는 이진 부동소수 표현 때문에 round(0.695, 2) -> 0.69 가 된다.
    0.70 으로 적힌 조건과 키가 어긋나 매칭이 조용히 실패하므로 십진 반올림을 쓴다.
    """
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(str(float(value))).quantize(Decimal('0.01'),
                                                     rounding=ROUND_HALF_UP))


def _panel_key(panels):
    """재질/두께 조합을 순서 무관 키로 정규화. 재질은 주재질만 사용."""
    return tuple(sorted((material_key(material), _round_thickness(thickness))
                        for material, thickness in panels))


def _row_label(ws, cols, row):
    """그 행을 가리키는 이름. 타점순서 -> 계열(LH/RH) 순으로 있는 값을 쓴다.

    조건표마다 어느 칸에 번호를 적는지가 달라서(실제 표는 계열 칸에만 적혀 있다)
    한 칸만 보면 행 전체를 건너뛰게 된다.
    """
    for key in ('seq', 'lh', 'rh'):
        col = cols.get(key)
        if col:
            value = ws.cell(row=row, column=col).value
            if value is not None:
                return value
    return None


def build_condition_db(mock_path: str):
    """용접조건표 엑셀을 읽어 {정규화된 판넬조합: WeldCondition} DB를 만든다.

    반환값: (db, conflicts). conflicts는 같은 판넬조합인데 조건(통전/가압력)이
    서로 다른 행이 둘 이상 존재하는 경우의 목록 — DB 자체의 데이터 품질 문제이므로
    호출측에서 반드시 확인해야 한다 (나중에 들어온 행이 먼저 것을 덮어씀).
    """
    wb = openpyxl.load_workbook(mock_path, data_only=True)
    ws = wb['용접조건표']
    # 열 위치는 헤더 이름으로 찾는다. R열이 겹수 -> 스퀴즈로 바뀐 적이 있어
    # 번호를 박아두면 조용히 엉뚱한 값을 읽는다.
    cols = resolve_columns(ws)
    db = {}
    conflicts = []

    for r in range(first_data_row(ws), ws.max_row + 1):
        weld_no = _row_label(ws, cols, r)
        if weld_no is None:
            continue

        panels = []
        for mat_col, thk_col in zip(cols['materials'], cols['thicknesses']):
            material = ws.cell(row=r, column=mat_col).value
            thickness = ws.cell(row=r, column=thk_col).value
            if material and isinstance(thickness, (int, float)):
                panels.append((material, thickness))
        if not panels:
            continue

        pulses = []
        for cur_col, time_col in cols['pulses']:
            cur = ws.cell(row=r, column=cur_col).value
            tm = ws.cell(row=r, column=time_col).value
            if isinstance(cur, (int, float)) and isinstance(tm, (int, float)):
                pulses.append((cur, tm))
        force = ws.cell(row=r, column=cols['force']).value if cols['force'] else None
        note = ws.cell(row=r, column=cols['note']).value if cols['note'] else None

        key = _panel_key(panels)
        new_cond = WeldCondition(
            pulses=tuple(pulses),
            force=force,
            panel_count=len(panels),
            subtotal=round(sum(t for _, t in panels), 2),
            source_weld_no=str(weld_no),
            squeeze=ws.cell(row=r, column=cols['squeeze']).value if cols['squeeze'] else None,
            alt_materials=tuple(split_alt(m)[1] for m, _ in panels),
            origin=read_origin(note),
            source_file=os.path.basename(mock_path),
        )
        existing = db.get(key)
        if existing is None:
            db[key] = new_cond
            continue

        winner, conflict = _merge_condition(existing, new_cond, key)
        db[key] = winner
        if conflict:
            conflicts.append(conflict)
    return apply_median(db), conflicts


def _merge_condition(existing: WeldCondition, new_cond: WeldCondition, key):
    """같은 판넬조합 키에 조건이 이미 있을 때 어느 쪽을 쓸지 정한다.

    실측(승인조건)이 가상 데이터보다 항상 우선한다. 등급이 같으면(둘 다
    실측이거나 둘 다 가상) 값을 하나 임의로 고르지 않고 후보(variants)로
    모아둔다 - 전부 다 읽고 나면 apply_median()이 항목별(전류/시간/가압력
    각각) 중앙값으로 확정하고 '검토 필요'(needs_review)로 표시한다(팀
    결정 - 승인조건이 여러 개일 때 먼저 온 것을 임의로 쓰는 대신 중앙값을
    대푯값으로 쓰고 그 사실을 결과물에 그대로 드러내는 쪽을 택함).
    반환값의 기준 레코드는 그대로 첫 레코드를 베이스로 유지한다
    (source_weld_no 등 메타데이터 출처) - 값(pulses/force) 자체는
    이 함수가 아니라 이후 apply_median()이 최종 확정한다.
    """
    if existing.is_approved and not new_cond.is_approved:
        return existing, None
    if new_cond.is_approved and not existing.is_approved:
        return new_cond, None
    conflict = None
    if (existing.pulses, existing.force) != (new_cond.pulses, new_cond.force):
        conflict = (key, existing.source_weld_no, new_cond.source_weld_no)
        # 값이 다른 후보를 모아둔다. 여기서 바로 중앙값을 내지 않는 이유는
        # 아직 뒤에 더 나올 수 있어서다 - 전부 읽은 뒤 apply_median()이 낸다.
        existing = replace(existing, variants=_collect_variants(existing, new_cond))
    return existing, conflict


def _collect_variants(existing: WeldCondition, new_cond: WeldCondition):
    """값이 다른 조건 후보들을 중복 없이 모은다(자기 자신 포함)."""
    seen = list(existing.variants) or [existing]
    for cond in (new_cond,):
        if all((cond.pulses, cond.force) != (v.pulses, v.force) for v in seen):
            seen.append(cond)
    return tuple(seen)


def _median_of(values, integral=False):
    """중앙값. 짝수 개면 가운데 둘의 평균이라 관측되지 않은 값이 나올 수 있다.

    integral=True 는 시간(CY)·가압력처럼 원래 정수로 쓰는 항목에만 준다.
    전류는 7.5kA 처럼 소수가 정상 값이므로 반올림하면 안 된다.
    """
    values = [v for v in values if isinstance(v, (int, float))]
    if not values:
        return None
    med = statistics.median(values)
    if integral and all(float(v).is_integer() for v in values):
        return int(Decimal(str(med)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    return round(med, 2)


def apply_median(db):
    """같은 판넬조합에 조건이 여러 개인 키를 항목별 중앙값으로 확정한다.

    전류/시간/가압력을 각각 따로 중앙값 내므로, 어느 한 승인조건을 그대로
    쓰는 게 아니라 항목별 대푯값이 된다 - 그래서 이런 키는 결과물에서
    '검토 필요'로 표시해 담당자가 반드시 보게 한다(needs_review).
    """
    for key, cond in list(db.items()):
        if len(cond.variants) < 2:
            continue
        stages = max(len(v.pulses) for v in cond.variants)
        pulses = []
        for i in range(stages):
            cur = _median_of([v.pulses[i][0] for v in cond.variants
                              if len(v.pulses) > i and v.pulses[i][0] is not None])
            cy = _median_of([v.pulses[i][1] for v in cond.variants
                             if len(v.pulses) > i and v.pulses[i][1] is not None],
                            integral=True)
            if cur is None and cy is None:
                continue
            pulses.append((cur, cy))
        db[key] = replace(cond,
                          pulses=tuple(pulses),
                          force=_median_of([v.force for v in cond.variants],
                                           integral=True))
    return db


def _merge_dbs(dbs_and_conflicts):
    """여러 (db, conflicts) 쌍을 파일 순서대로 하나로 합친다.

    build_condition_db() 안의 우선순위 규칙(_merge_condition)을 파일
    경계에도 그대로 적용한다 - 실측 승인조건 우선, 동급이면 먼저 온 파일이
    이긴다.
    """
    merged_db = {}
    merged_conflicts = []
    for db, conflicts in dbs_and_conflicts:
        merged_conflicts.extend(conflicts)
        for key, new_cond in db.items():
            existing = merged_db.get(key)
            if existing is None:
                merged_db[key] = new_cond
                continue
            winner, conflict = _merge_condition(existing, new_cond, key)
            merged_db[key] = winner
            if conflict:
                merged_conflicts.append(conflict)
    return apply_median(merged_db), merged_conflicts


def _origin_of(row):
    """legacy 행 하나의 출처. 태그가 명시된 경우에만 그것을 따른다."""
    origin = read_origin(row.get('비고'))
    return origin if origin != ORIGIN_UNKNOWN else ORIGIN_REAL


def _build_condition_db_from_legacy_rows(rows, source_path):
    """legacy_converter.read_legacy()가 돌려준 정규화된 행으로 바로 DB를 만든다.

    예전엔 이 행들을 다시 우리 템플릿 xlsx에 써서(legacy_converter.
    write_to_template) build_condition_db()로 재입력하는 왕복을 거쳤다 -
    파일 I/O만 느려지고("_변환.xlsx" 하나 만드는 데도 몇 초씩 걸림) 원본
    옆에 부산물 파일만 남았다(실제로 지적받음 - "변환하지 말고 그냥
    파일을 그대로 읽어서 처리 못 하나"). read_legacy()가 이미 값을 다
    갖고 있으므로 파일을 거치지 않고 바로 WeldCondition을 만든다.

    write_to_template이 변환된 모든 행에 무조건 '[실측]' 태그를 달아
    저장했던 것과 똑같이, origin은 항상 ORIGIN_REAL로 둔다(과거
    승인조건표에서 온 값이라는 전제는 그대로 유지). squeeze는 그 왕복
    에서도 실제로는 한 번도 채워진 적이 없던 필드라(변환기가 쓰는
    '유지시간' 칸과 build_condition_db가 읽는 'squeeze' 칸이 서로 다른
    열이라 왕복해도 안 채워졌었음) 여기서도 None으로 둔다 - 동작을
    새로 바꾸지 않는다.
    """
    db = {}
    conflicts = []
    for row in rows:
        weld_no = row['타점']
        panels = [(mat, thk) for _pn, mat, thk in row['panels'] if thk is not None]
        if not panels:
            continue
        pulses = tuple((cur, cy) for cur, cy in row['pulses']
                       if isinstance(cur, (int, float)) and isinstance(cy, (int, float)))

        key = _panel_key(panels)
        new_cond = WeldCondition(
            pulses=pulses,
            force=row.get('가압력'),
            panel_count=len(panels),
            subtotal=round(sum(t for _, t in panels), 2),
            source_weld_no=str(weld_no),
            squeeze=row.get('스퀴즈'),
            alt_materials=tuple(split_alt(m)[1] for m, _ in panels),
            # 비고에 [실측]/[가상] 태그가 명시돼 있으면 그것을 따른다.
            # 태그가 없으면 기존대로 ORIGIN_REAL(과거 승인조건표에서 왔다는
            # 전제)로 둔다 - 태그가 있는 파일에서만 동작이 달라진다.
            #
            # 이걸 안 보고 무조건 ORIGIN_REAL로 두면, 파일에 [가상]이라고
            # 적혀 있어도 승인조건으로 취급된다. lookup은 실측이 가상을
            # 항상 이기게 돼 있어서, 같은 판넬조합에 진짜 승인조건과
            # 가상값이 같이 있으면 가상값이 승인값을 밀어낸다.
            origin=_origin_of(row),
            source_file=os.path.basename(source_path),
        )
        existing = db.get(key)
        if existing is None:
            db[key] = new_cond
            continue
        winner, conflict = _merge_condition(existing, new_cond, key)
        db[key] = winner
        if conflict:
            conflicts.append(conflict)

    if not rows:
        raise ValueError(
            f'조건 DB 파일 형식을 알아볼 수 없습니다: {source_path}\n'
            '우리 템플릿(시트 "용접조건표")도 아니고, 구버전/신버전 조건표 '
            '양식으로도 한 행도 읽지 못했습니다.'
        )
    return apply_median(db), conflicts


def _build_condition_db_auto_single(mock_path: str):
    """조건 DB로 아진산업이 준 원본 파일을 그대로 넣어도 되게 한다.

    우리 템플릿 형식(시트 '용접조건표')이면 지금까지처럼 그대로 읽고,
    아니면(신버전/구버전 원본을 변환 없이 그대로 준 경우) legacy_converter로
    메모리에서 바로 정규화해서 읽는다 - 담당자가 매번 미리 변환기를 따로
    돌려둘 필요도, 원본 옆에 변환 파일이 남을 필요도 없다.
    """
    wb = openpyxl.load_workbook(mock_path, data_only=True)
    if '용접조건표' in wb.sheetnames:
        return build_condition_db(mock_path)

    import legacy_converter
    rows = legacy_converter.read_legacy(mock_path)
    return _build_condition_db_from_legacy_rows(rows, mock_path)


def build_condition_db_auto(mock_paths):
    """조건 DB 파일 하나 또는 여러 개("과거 용접조건표" 복수 지정)를 읽는다.

    문자열이면 기존과 동일하게 파일 하나만 읽는다. 리스트면 각 파일을
    _build_condition_db_auto_single()로 따로 읽은 뒤 _merge_dbs()로
    파일 순서대로 병합한다(같은 우선순위 규칙 적용) - 실무자가 "과거
    용접조건표"를 여러 개 골라도 하나로 합쳐진 DB처럼 조회된다.
    """
    if isinstance(mock_paths, str):
        return _build_condition_db_auto_single(mock_paths)

    paths = list(mock_paths)
    if len(paths) == 1:
        return _build_condition_db_auto_single(paths[0])
    results = [_build_condition_db_auto_single(p) for p in paths]
    return _merge_dbs(results)


def match_condition(panels, db: dict) -> Optional[WeldCondition]:
    """panels: [(material, thickness), ...]. 정확히 일치하는 DB 항목만 반환."""
    key = _panel_key(panels)
    return db.get(key)


# ----------------------------------------------------------------------
# 유사조건 추천 (2단계) - 정확일치가 없을 때만 쓰는 보조 수단.
#
# 원래 설계 원칙 그대로: 정확일치(1단계)가 항상 우선이고, 이건 "추천"일
# 뿐 자동 확정이 아니다 - 최종은 담당자가 본다. WeldConditionLookup에
# similar_threshold를 넘겨야만 켜진다 (기본은 꺼짐, 기존 동작 그대로).
# ----------------------------------------------------------------------

# 재질 기본코드 -> 대표 인장강도(MPa). 유사도 계산용 근사치일 뿐
# 실제 재질 스펙이 아니다 - 후보를 대충 가까운 순서로 줄 세우는 용도.
STRENGTH = {
    'SPCC': 270, 'SGACC': 270, 'SGACUD': 270, 'SGACEN': 270, 'SGARC': 270,
    'SPRC340': 340, 'CR340LA': 340, 'CR440': 440,
    'SPFC590': 590, 'SPFC590DP': 590, 'SGAFC780DP': 780, 'SPFC780': 780,
    'SPFC980': 980, 'SPFC980Y': 980, '22MNB5': 1500,
}


def _strength(material_key_str):
    """정규화된 재질 키 -> 대표 강도. 등록 코드로 시작하면 그 값, 아니면 이름에서 숫자만 추출."""
    for code, s in STRENGTH.items():
        if material_key_str.startswith(code):
            return s
    m = re.search(r'(\d{3,4})', material_key_str)
    return int(m.group(1)) if m else 270


def _profile(panels):
    """유사도 비교용 프로파일: (겹수, 총두께, 최고강도, 평균강도).

    panels: [(material, thickness), ...] - material은 material_key()
    정규화 전 표기든 후든 상관없다(여기서 다시 정규화한다).
    """
    keyed = [(material_key(m), t) for m, t in panels]
    total = round(sum(float(t) for _, t in keyed), 2)
    strengths = [_strength(m) for m, _ in keyed]
    return len(keyed), total, max(strengths), sum(strengths) / len(strengths)


def similar_conditions(panels, db: dict, k=3):
    """정확일치가 없을 때 두께/강도/겹수 기반으로 가까운 조건 Top-k를 찾는다.

    반환: ((거리, 신뢰도 0~1, key, WeldCondition), ...) - 거리가 작을수록 유사.
    거리 = 총두께차/2.0 + 최고강도차/400 + 평균강도차/400 + 겹수차(가중치 큼).
    겹수가 다르면 사실상 순위 밖으로 밀려나도록 설계됐다.
    """
    qn, qt, qmax, qavg = _profile(panels)
    scored = []
    for key, cond in db.items():
        cn, ct, cmax, cavg = _profile(key)   # db의 key는 이미 (material_key, thickness) 튜플
        d = (abs(qt - ct) / 2.0
             + abs(qmax - cmax) / 400.0
             + abs(qavg - cavg) / 400.0
             + abs(qn - cn) * 1.0)
        conf = max(0.0, 1.0 - d)
        scored.append((round(d, 3), round(conf, 3), key, cond))
    scored.sort(key=lambda x: x[0])
    return tuple(scored[:k])


def describe_key(key):
    """조합 키(정규화된 (재질, 두께) 튜플들) -> 사람이 읽는 문자열."""
    return ' + '.join(f'{m} {t}' for m, t in key)