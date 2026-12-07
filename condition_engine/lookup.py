"""용접번호 하나로 판넬조합·재질·두께·용접조건을 전부 조회한다.

요구사항("도면 용접번호 입력시 자동으로 판넬조합 및 재질정보가 자동으로 입력되고
보유하고 있는 최적용접조건이 설정") 그대로의 진입점.

    용접번호
      -> ① 용접점 DB     : 어떤 판넬들을 접합하는지        (weld_point_db)
      -> ② 품번 마스터   : 각 판넬의 재질·두께             (part_master)
      -> ③ 조건 DB       : 재질+두께 조합에 맞는 용접조건  (matcher)

중간에 못 알아낸 게 있으면 그 자리에서 멈추고 사유를 status에 남긴다.
값을 임의로 추정해서 채우지 않는다 - 최종 확정은 담당자 몫.

사용법:
    python lookup.py <용접번호>
    python lookup.py <용접번호> --points <용접점CSV> --conditions <조건표xlsx>
"""

import argparse
import os
import sys
from dataclasses import dataclass
from typing import Optional


if sys.platform == 'win32' and sys.stdout is not None:
    # PyInstaller windowed(console=False) 빌드에서는 콘솔이 없어 stdout/stderr가
    # None이라 reconfigure 호출 자체가 AttributeError로 죽는다(실제로 겪음) -
    # 콘솔이 있을 때만(CLI로 직접 실행) 인코딩을 맞춘다.
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')


from cli import (
    add_source_options,
    check_inputs,
    DEFAULT_WELD_POINTS,
    DEFAULT_PART_MASTER,
    DEFAULT_CONDITION_DB,
)

from matcher import (
    build_condition_db_auto,
    match_condition,
    similar_conditions,
    describe_key,
    WeldCondition,
    ORIGIN_PREDICTED,
)

from part_master import (
    resolve_part,
    load_part_master,
    PartInfo,
)

from weld_point_db import (
    build_weld_point_index,
    find_weld_point,
    read_weld_points,
    find_weld_point_by_series,
    weld_point_no,
    SERIES_NOT_FOUND,
    SERIES_AMBIGUOUS,
)

import spec_filter
import server_client


# ---------------------------------------------------------------------------
# 기본 조건 DB 경로
# ---------------------------------------------------------------------------

# GUI의 "과거용접조건표" 입력칸을 비워두면(실무자가 매번 파일을 고르지 않아도
# 되게, 실제로 요청받음) 대신 이 고정 폴더에 있는 조건표를 자동으로 전부
# 읽어서 쓴다. generate_report.py의 TEMPLATE_PATH와 같은 이유로 PyInstaller로
# 묶었을 때 경로가 달라지는 것까지 처리한다.
if getattr(sys, 'frozen', False):
    _CONDITION_DB_DATA_ROOT = os.path.join(
        sys._MEIPASS,
        'data',
    )
else:
    _CONDITION_DB_DATA_ROOT = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        '..',
        'data',
    )

DEFAULT_CONDITION_DB_DIR = os.path.join(
    _CONDITION_DB_DATA_ROOT,
    'raw',
    'condition_db',
)


# 2026-08-31 추가.
# 수정 전 백업본이 실제 승인조건과 같이 읽히지 않도록 제외한다.
_BACKUP_MARKERS = (
    '.backup',
    '_backup',
    '.bak',
    '_bak',
    '_old',
    '수정전',
    '_구버전',
)


def _is_backup_name(fname: str) -> bool:
    low = fname.lower()
    return any(
        marker in low
        for marker in _BACKUP_MARKERS
    )


def default_condition_db_paths() -> list:
    """DEFAULT_CONDITION_DB_DIR 안의 모든 .xlsx를 과거 조건표로 쓴다.

    이 폴더는 data/raw 밑이라 gitignore 대상이다.
    팀원마다 자기 컴퓨터에 실제 승인된 조건표 파일들을 이 폴더에 넣어둔다.

    폴더가 없거나 비어 있으면 빈 리스트를 반환한다.
    Excel 임시파일과 백업본은 제외한다.

    구/신버전 원본뿐 아니라 PE DR 계열형 원본도
    build_condition_db_auto가 legacy_converter로 자동 인식한다.

    차종별로 하위 폴더(CN8/LX3/NQ5a/NX5 등)를 나눠서 정리해두는 경우가
    실제로 있어서(최상위에만 있는 게 아니라) 하위 폴더까지 재귀적으로
    다 훑는다 - 최상위 파일만 보면 하위 폴더 안 조건표가 조용히
    통째로 빠진다(실제로 지적받음).
    """
    if not os.path.isdir(DEFAULT_CONDITION_DB_DIR):
        return []

    paths = []

    for root, _dirs, files in os.walk(DEFAULT_CONDITION_DB_DIR):
        for filename in files:
            if (
                filename.lower().endswith('.xlsx')
                and not filename.startswith('~$')
                and not _is_backup_name(filename)
            ):
                paths.append(os.path.join(root, filename))

    return sorted(paths)


# ---------------------------------------------------------------------------
# status 값
# ---------------------------------------------------------------------------

OK = 'OK'
NO_WELD_POINT = '용접번호 없음'
MATERIAL_UNKNOWN = '재질 확인 필요'
NO_CONDITION = '조건 없음 - 검토 필요'
SIMILAR = '유사조건 추천 - 검토 필요'
AMBIGUOUS_SERIES = '계열 번호 중복 - 확인 필요'
PREDICTED = 'ML 예측값 - 검토 필요'   # 정확일치/유사조건 둘 다 없어서 팀 서버 ML이 추정
# 2026-09-03 추가. PREDICTED와 다른 별도 상태로 뺀 이유: 이쪽은 2통전 전류/
# 시간 값을 아예 안 준다(비워둠) - generate_report.py가 PREDICTED와 같은
# 취급을 하면 값이 없는데도 있는 것처럼 칸을 채우려다 죽거나, 반대로
# 다펄스 경고 없이 그냥 빈 칸으로만 남아 실무자가 이유를 못 알아본다.
PREDICTED_PULSE = 'ML 예측값 - 다펄스, 검토 필요'   # 이 조합은 통전방식 자체가 다름 - 전류/시간 미제공
# 2026-09-04 추가. server/ml.py의 predict()가 confidence를 '낮음(...)'으로
# 주면(재질조합 자체가 없거나, 재질조합은 있어도 이 두께조합이 처음이라
# 완전 외삽인 경우) 값을 아예 안 보여준다 - "ML이 추정은 했다"는 사실 자체가
# 담당자에게 잘못된 확신을 줄 수 있어서, NO_CONDITION과는 다른 문구로 구분만
# 해서 값 없이 돌려준다. PR12 병합 시 generate_report.py/CLAUDE.md에는 이미
# 이 상태를 쓰는 코드가 있었는데 lookup.py 쪽 실제 분기가 빠져 있어서 채움.
NO_CONDITION_LOW_CONF = '조건 없음 - ML 신뢰도 낮음'

# ── 스퀴즈 디폴트 (2026-09-01) ──────────────────────────────────────
# 스퀴즈(가압력 도달시간)는 재질·두께가 아니라 **용접건**이 정하는 설비값이다.
# 원본 조건표를 호기 단위로 뜯어보면 건별로 고정이다:
#   NX5 DASH  49개 시트 중 46개가 단일값 (COWL #R7~#R12는 3.0, MAIN #R6은 10.0,
#             나머지는 대체로 5.0)
#   NX5 SIDE  호기 x 좌우로 고정 - 같은 시트/같은 재질/같은 가압력 380인데
#             LH 11점은 전부 150ms(9CY), RH 11점은 전부 50ms(3CY)
#   CN8/LX3   전 라인 3.0 단일값 (2,037건)
# 즉 "이 타점이 몇 호기 어느 쪽 건에 붙는가"가 정하는데, 도면에는 그 정보가
# 없다(공정 설계가 나중에 정한다). ML로 맞히려던 시도는 실패했다 - 차종 단위
# 분할로 재면 ML 55.8% < "항상 3.0" 63.3%. 못 맞힌 게 아니라 입력에 정답을
# 결정할 정보가 없었던 것이다.
#
# 그래서 예측하지 않고 아진이 명시한 디폴트를 쓴다:
#   아진 "스퀴즈는 기본 디폴트값이 3CY로 사용합니다. 스퀴즈 = 가압력 도달시간.
#         스퀴즈값이 길게되면 가압력 도달시간이 증가하여 용접이 안정됨"
# 보유 실측 4,123건 중 3.0CY가 2,612건(63.4%)으로 가장 많다.
# ⚠️ 이 값은 예측이 아니라 **디폴트**다 - 결과 엑셀 비고에 반드시 그렇게
#    표기해서(generate_report.py) 담당자가 검증된 값으로 오해하지 않게 한다.
#    호기가 확정되면 그 건의 실제 설정값으로 담당자가 바꿔야 한다.
DEFAULT_SQUEEZE_CY = 3.0

# ── 1통전(예열) 디폴트 (2026-09-01) ─────────────────────────────────
# 1통전도 학습하지 않는다. 보유 실측 5,740건에서 사실상 상수라 ML 이득이 0이고
# (조합 분할 99.8% vs "항상 최빈값" 99.8%), 학습시키면 "모델이 6.0kA로
# 예측했습니다"라는 근거 없는 확신만 붙는다. 대신 디폴트로 채운다.
#
#   시간 3.0CY  - 아진 확인: "1통전 시간은 보통 3CY을 사용함 -> 길게해도
#                 무관하나 1통전은 예열이기때문에 3CY로도 충분하다고 판단"
#                 실측 5,740건 중 5,702건(99.34%)이 3.0CY.
#   전류 6.0kA  - ⚠️ 아진 미확인(시간만 답변받았다). 실측 5,740건 중
#                 5,726건(99.76%)이 6.0kA인 것에만 근거한다.
#
# ⚠️ 아진의 두 답변에 긴장이 있다. 앞서는 "1통전은 라인고정값 아닙니다.
#    두께,재질등 경우에 따라 달라집니다"라고 했고, 뒤에는 "보통 3CY,
#    3CY로도 충분"이라고 했다. 실제로는 변할 수 있으나 3CY가 표준이라는
#    뜻으로 읽었다. 그래서 예측이 아니라 **디폴트**로만 넣고, 결과 엑셀
#    비고에 그렇게 밝힌다(generate_report.py). 담당자가 확정해야 한다.
DEFAULT_PULSE1_CURRENT = 6.0
DEFAULT_PULSE1_TIME_CY = 3.0

# ── ML 예측 근거 문구에 쓰는 편차(uncertainty) 포맷 (2026-09-04 추가) ──────
# server/ml.py predict()가 타깃별로 계산해 돌려주는 uncertainty(트리 500개
# 예측값의 표준편차)를 사람이 읽을 문구로 바꾼다. 지금까지는 서버가 계산만
# 하고 아무도 안 읽어서 최종 엑셀까지 전달된 적이 없었다 - 여기서 처음
# source_note에 실어 보낸다.
_UNC_LABELS = {'current': '전류', 'time_cy': '시간', 'force': '가압력'}


def _format_uncertainty(uncertainty, keys):
    """uncertainty: predict() 응답의 'uncertainty' dict. keys: 문구에 넣을
    타깃만 골라서 넘긴다 - 다펄스 조합은 전류/시간을 아예 안 쓰므로 그 편차를
    보여주면 오히려 헷갈린다(호출부에서 갈라 넘김)."""
    parts = [f'{_UNC_LABELS[k]}±{uncertainty[k]}'
            for k in keys if uncertainty.get(k) is not None]
    return f', 편차({", ".join(parts)})' if parts else ''


def _format_examples(examples):
    """predict() 응답의 'similar_examples'를 사람이 읽을 문구로 바꾼다
    (2026-09-04 추가). "신뢰도 보통/높음" 같은 등급 대신, 이 값이 실제로
    어떤 DB 기록(차종·두께·실측값)에 근거했는지 그대로 보여준다 - 판단은
    담당자 몫으로 남긴다."""
    if not examples:
        return ''
    parts = []
    for e in examples:
        bits = []
        if e.get('drawing'):
            bits.append(str(e['drawing']))
        minv, maxv = e.get('min_thk'), e.get('max_thk')
        if minv is not None and maxv is not None:
            bits.append(f'{minv:.2g}/{maxv:.2g}mm')
        vals = []
        if e.get('current') is not None:
            vals.append(f"{e['current']:.1f}kA")
        if e.get('time_cy') is not None:
            vals.append(f"{e['time_cy']:.1f}CY")
        if e.get('force') is not None:
            vals.append(f"{e['force']:.0f}kgf")
        if vals:
            bits.append('실측 ' + '/'.join(vals))
        parts.append(' '.join(bits))
    return f", 근거({'; '.join(parts)})"


def _format_pulse_hint(hint):
    """predict() 응답의 'pulse_hint'(다펄스 전용 전류/반복횟수 후보 예측)를
    사람이 읽을 문구로 바꾼다 (2026-09-07 추가).

    다펄스 행만 따로 모아 학습한 별도 모델의 결과다 - 기존엔 다펄스로
    판정되면 아무 참고 값도 없이 "확인 필요"만 떴는데(단일통전 값은 다른
    물리라 못 씀), 이제 그 자리에 실제로 쓸모 있는 참고치를 더한다:
    - current: 버스트 전류 참고값(차종 단위 검증 MAE 0.567 - server/ml.py
      train() 주석 참고). 값을 준다고 "이대로 쓰라"는 뜻이 아니라 참고용이다.
    - n_candidates: 반복횟수(N) 확답이 아니라 유력 후보 상위 2개+확률 -
      정확일치로는 못 미더워서(top-1 57.5%) 등급/확답을 우리가 대신
      정하지 않고 후보를 보여주고 사람이 고르게 한다(§10 이후 방향과 동일).
    근거가 없으면(구모델·데이터 부족) 빈 문자열 - 문구가 안 깨짐."""
    if not hint:
        return ''
    parts = []
    if hint.get('current') is not None:
        parts.append(f"버스트 전류 참고값 약 {hint['current']:.1f}kA")
    cands = hint.get('n_candidates')
    if cands:
        cand_txt = '/'.join(f"{c['n']}회({c['prob']:.0%})" for c in cands)
        parts.append(f"반복횟수 후보 {cand_txt}")
    if not parts:
        return ''
    return ' ' + ' / '.join(parts) + '.'


@dataclass
class LookupResult:
    weld_no: str
    series: str = ''
    panels: tuple = ()
    condition: Optional[WeldCondition] = None
    status: str = OK

    # 원본 WeldPoint.
    # distance / panel 정보 등을 확인할 때 사용.
    weld_point: object = None

    # status == SIMILAR일 때:
    # ((거리, 신뢰도, key, cond), ...)
    candidates: tuple = ()

    # spec_xlsx 지정 시:
    # 현재 판넬 조합이 성립하는 사양 이름들
    spec_matches: tuple = ()

    # 실제 판넬 선택 방식
    # REL_SURFACE / SPEC_GEOMETRY / STRUCTURE 등
    panel_method: str = ''

    @property
    def far_panels(self) -> tuple:
        """Shell 최소거리가 커서 접합 대상인지 의심스러운 판넬들."""
        if self.weld_point is None:
            return ()

        return tuple(
            panel
            for panel in self.weld_point.panels
            if panel.is_far
        )

    @property
    def panel_count(self) -> int:
        return len(self.panels)

    @property
    def subtotal(self) -> Optional[float]:
        if (
            not self.panels
            or not all(
                panel.is_resolved
                for panel in self.panels
            )
        ):
            return None

        return round(
            sum(
                panel.thickness
                for panel in self.panels
            ),
            2,
        )


class WeldConditionLookup:
    """세 DB를 한 번만 읽어두고 용접번호 조회를 반복 수행한다."""

    def __init__(
        self,
        weld_points_csv=DEFAULT_WELD_POINTS,
        part_master_csv=DEFAULT_PART_MASTER,
        condition_db_xlsx=DEFAULT_CONDITION_DB,
        spec_xlsx=None,
        similar_threshold=None,
        precomputed_specs=None,
        structure_json=None,
    ):
        """용접 조건 조회기 초기화.

        spec_xlsx:
            사양(ASSY)별 구성표 입력.
            .xlsx 경로 또는 이미지 경로 목록.
            지정 안 하면 서버에 누적된 사양표를 조회한다.

        similar_threshold:
            정확일치가 없을 때 유사조건을 추천할 신뢰도 기준(0~1).
            None이면 유사조건 추천 자체를 사용하지 않는다.

        precomputed_specs:
            {사양: {품번: 수량}} 형태로 이미 읽어둔 사양정보.
            GUI worker에서 OCR을 별도 프로세스로 수행했을 경우 사용한다.

        structure_json:
            IGES Type402 구조정보 JSON.
            ASSY -> 실제 물리 판넬 관계 및 용접점별 구조 컨텍스트를
            사양별 판넬 선택에 사용한다.
        """

        # ------------------------------------------------------------------
        # 용접점 / 부품 / 조건 DB
        # ------------------------------------------------------------------

        self.weld_points = build_weld_point_index(
            weld_points_csv
        )

        self.all_points = read_weld_points(
            weld_points_csv
        )

        self.part_master = (
            load_part_master(part_master_csv)
            if (
                part_master_csv
                and os.path.exists(part_master_csv)
            )
            else {}
        )

        self.condition_db, self.conflicts = (
            build_condition_db_auto(
                condition_db_xlsx
            )
        )


        # ------------------------------------------------------------------
        # IGES에서 확인된 실제 품번 목록
        # ------------------------------------------------------------------

        # 사양표가 이미지(OCR)일 때 OCR 품번을 실제 IGES 품번 후보군에
        # 맞춰 보정하는 데 사용한다.
        known_part_numbers = {
            panel.part_number
            for weld_point in self.all_points
            for panel in weld_point.panels
            if panel.part_number
        }


        # ------------------------------------------------------------------
        # 사양표
        #
        # KDK 서버 연동 로직 유지
        # ------------------------------------------------------------------

        if precomputed_specs is not None:
            # GUI worker가 OCR을 별도 프로세스에서 처리한 경우.
            self.specs = precomputed_specs

        elif spec_xlsx:
            # 이번 실행에서 사용자가 사양표를 직접 지정한 경우.
            self.specs = spec_filter.load_spec(
                spec_xlsx,
                known_part_numbers=known_part_numbers,
            )

            if self.specs:
                # 이번에 직접 지정한 사양표를 다음 실행에서도 활용할 수 있도록
                # 서버 DB에 누적한다.
                #
                # 서버 연결 실패가 실제 조건표 생성까지 막으면 안 되므로
                # server_client 내부에서 실패를 방어한다.
                #
                # 2026-09-02: 이미지(OCR) 결과는 '검토필요'로 올린다.
                # 예전엔 xlsx든 캡처든 똑같이 올렸는데, 그 결과 08-31에
                # 캡처 1장을 시험해본 OCR 출력 24건이 공용 DB에 '쓸 수 있는
                # 사양표'로 들어가 있었다. 사양 하나짜리 표를 4개로 읽고
                # ('U110-EN000' / 'U10-ENOBO' / '2U2Z0-ENCCO' / 'M20-ENC6O')
                # 0을 O·6으로 오독한 품번까지 그대로였다. 그게 남아 있으면
                # 사양표를 안 붙이고 돌린 실행이 fetch_all_specs()로 그걸
                # 집어와 없는 사양으로 판넬을 걸러낸다.
                # 저장은 그대로 하되(나중에 사람이 확인해 승격할 수 있게)
                # 자동으로 흘러다니지는 못하게 한다.
                _is_image = not isinstance(spec_xlsx, str)
                source_label = (
                    spec_xlsx
                    if isinstance(spec_xlsx, str)
                    else f'{len(spec_xlsx)}장 캡처 이미지'
                )

                server_client.upload_spec(
                    self.specs,
                    source_file=source_label,
                    status='검토필요' if _is_image else '확정',
                )

        else:
            # 사양표를 이번에 첨부하지 않았으면
            # 과거 서버에 누적된 사양표를 조회한다.
            #
            # 서버가 꺼져 있으면 fetch_all_specs()가
            # None을 반환하도록 설계되어 있다.
            self.specs = server_client.fetch_all_specs()


        # ------------------------------------------------------------------
        # KSJ - IGES Type402 구조 메타데이터
        #
        # 77타점 검증 로직 유지
        # ------------------------------------------------------------------

        self.structure_metadata = {}
        self.assy_to_parts = {}
        self.assy_variants = {}
        self.weld_context = {}

        if (
            structure_json
            and os.path.exists(structure_json)
        ):
            try:
                import json

                with open(
                    structure_json,
                    encoding='utf-8',
                ) as file:
                    self.structure_metadata = (
                        json.load(file)
                        or {}
                    )


                # ----------------------------------------------------------
                # 용접점별 Type402/WELD 구조 컨텍스트
                #
                # 현재 용접점이 어느 ASSY family에 속하는지
                # 사양 필터가 판단할 때 사용한다.
                # ----------------------------------------------------------

                self.weld_context = (
                    self.structure_metadata.get(
                        'weld_context',
                        {},
                    )
                    or {}
                )


                # ----------------------------------------------------------
                # ASSY -> 실제 물리 판넬
                # ----------------------------------------------------------

                self.assy_to_parts = {
                    spec_filter.normalize_part_no(key): {
                        spec_filter.normalize_part_no(part)
                        for part in (values or [])
                    }
                    for key, values
                    in self.structure_metadata.get(
                        'assy_to_parts',
                        {},
                    ).items()
                }


                # ----------------------------------------------------------
                # ASSY variant 구조
                # ----------------------------------------------------------

                self.assy_variants = {}

                for key, variants in (
                    self.structure_metadata.get(
                        'assy_variants',
                        {},
                    ).items()
                ):
                    normalized_key = (
                        spec_filter.normalize_part_no(
                            key
                        )
                    )

                    rows = []

                    for record in variants or []:

                        if isinstance(record, dict):
                            item = dict(record)

                            item['parts'] = [
                                spec_filter.normalize_part_no(
                                    part
                                )
                                for part in (
                                    record.get('parts')
                                    or []
                                )
                                if spec_filter.normalize_part_no(
                                    part
                                )
                            ]

                            rows.append(item)

                        else:
                            rows.append(
                                {
                                    'parts': [
                                        spec_filter.normalize_part_no(
                                            part
                                        )
                                        for part in (
                                            record
                                            or []
                                        )
                                        if spec_filter.normalize_part_no(
                                            part
                                        )
                                    ]
                                }
                            )

                    if rows:
                        self.assy_variants[
                            normalized_key
                        ] = rows

            except Exception:
                # 구조 메타데이터를 읽지 못해도
                # 기존 사양/거리 기반 로직은 계속 실행되도록 폴백한다.
                self.structure_metadata = {}
                self.assy_to_parts = {}
                self.assy_variants = {}
                self.weld_context = {}


        self.similar_threshold = similar_threshold


    def all_weld_numbers(self) -> list:
        """전체 용접점을 CSV 순서대로 한 번씩 반환한다.

        인덱스에는 이름/순번 양쪽 키가 모두 들어가기 때문에
        인덱스 key를 직접 순회하면 동일 용접점이 중복될 수 있다.
        """

        return [
            point.weld_name
            or point.weld_no
            for point in self.all_points
        ]


    def _resolve_panel(
        self,
        row,
    ) -> PartInfo:
        """추출 CSV 재질/두께를 우선하고 없을 때만 마스터로 보완."""

        if (
            row.material
            and row.thickness is not None
        ):
            return PartInfo(
                row.part_number,
                row.material,
                row.thickness,
                source='csv',
            )

        return resolve_part(
            row.part_number,
            self.part_master,
        )


    def _resolve_and_match(
        self,
        weld_no,
        panel_rows,
    ) -> LookupResult:
        """PanelRow 목록 -> LookupResult.

        lookup() / lookup_for_spec() 공용 처리.

        순서:
            1. 판넬 재질/두께 resolve
            2. 사양 성립 여부 기록
            3. 승인 조건 정확일치
            4. 유사조건
            5. 서버 ML 예측
            6. 그래도 없으면 NO_CONDITION
        """

        panels = tuple(
            self._resolve_panel(row)
            for row in panel_rows
        )

        result = LookupResult(
            weld_no=weld_no,
            panels=panels,
        )


        # ------------------------------------------------------------------
        # 재질/두께 미확인
        # ------------------------------------------------------------------

        if (
            not panels
            or not all(
                panel.is_resolved
                for panel in panels
            )
        ):
            result.status = MATERIAL_UNKNOWN
            return result


        # ------------------------------------------------------------------
        # 현재 조합이 성립하는 사양
        #
        # KSJ 구조정보를 반드시 같이 전달한다.
        # ------------------------------------------------------------------

        if self.specs is not None:
            result.spec_matches = tuple(
                spec_filter.find_specs_for_combo(
                    [
                        panel.part_no
                        for panel in panels
                    ],
                    self.specs,
                    assy_to_parts=self.assy_to_parts,
                    assy_variants=self.assy_variants,
                )
            )


        # ------------------------------------------------------------------
        # 재질 + 두께 조건키
        # ------------------------------------------------------------------

        pairs = [
            (
                panel.material,
                panel.thickness,
            )
            for panel in panels
        ]


        # ------------------------------------------------------------------
        # 1. 기존 승인조건 정확일치
        # ------------------------------------------------------------------

        condition = match_condition(
            pairs,
            self.condition_db,
        )

        if condition is None:

            # --------------------------------------------------------------
            # 2. 유사조건
            # --------------------------------------------------------------

            if self.similar_threshold is not None:

                candidates = similar_conditions(
                    pairs,
                    self.condition_db,
                )

                if (
                    candidates
                    and candidates[0][1]
                    >= self.similar_threshold
                ):
                    result.candidates = candidates
                    result.status = SIMILAR
                    return result

            # 정확일치도 유사조건도 없으면 팀 서버(축적된 실사용 데이터로 학습한
            # ML)에 물어본다. 서버가 꺼져있거나 아직 학습된 모델이 없으면
            # predict()가 조용히 None을 돌려주고, 그러면 지금까지 하던 대로
            # NO_CONDITION으로 빠진다 - 서버 문제로 조건표 생성이 막히면 안 된다.
            predicted = server_client.predict(pairs)
            if predicted is not None and str(predicted.get('confidence', '')).startswith('낮음'):
                # 신뢰도 낮음 - 값을 아예 안 보여준다(위 NO_CONDITION_LOW_CONF 주석 참고).
                result.status = NO_CONDITION_LOW_CONF
                return result
            if predicted is not None:
                values = predicted.get('values', {})
                current = values.get('current')
                time_cy = values.get('time_cy')
                force = values.get('force')
                # 스퀴즈: 서버는 예측하지 않는다(위 DEFAULT_SQUEEZE_CY 주석 참고).
                # 서버가 나중에 값을 주기 시작하면 그걸 우선하고, 없으면
                # 아진이 명시한 디폴트 3CY를 넣는다. 다펄스 여부와 무관하다
                # (스퀴즈=가압력 도달시간, 통전방식과 다른 단계다).
                squeeze = values.get('squeeze')
                if squeeze is None:
                    squeeze = DEFAULT_SQUEEZE_CY

                # ── 예측 근거 문구 (2026-09-04 확장) ────────────────────
                # 원래는 재질조합 학습건수/신뢰도만 보여줬다. 두 가지를 더
                # 추가한다:
                #   1) n_similar_thk - 재질조합은 흔해도 "이 두께조합"은
                #      학습 데이터에 없을 수 있다(예: 2.6/2.8mm). confidence
                #      문구에 이미 반영되지만(server/ml.py predict() 참고),
                #      숫자로도 같이 보여줘야 담당자가 "몇 건이길래 보통/
                #      높음인지" 판단할 수 있다.
                #   2) uncertainty - 트리 500개의 예측값이 서로 얼마나
                #      갈렸는지(표준편차). 이 조합이 학습 데이터와 동떨어져
                #      있으면 트리마다 답이 갈려 이 값이 커진다 - n_similar와
                #      다른, 모델 내부에서 나오는 별도의 조기 경고 신호다.
                #      지금까지는 서버가 계산만 하고 여기서 버려서 최종
                #      엑셀까지 한 번도 전달된 적이 없었다.
                # 다펄스/일반 두 갈래가 실제로 쓰는 타깃이 달라서(다펄스는
                # 전류·시간을 아예 안 주므로 가압력만) 편차 문구도 그에 맞춰
                # 갈라 만든다 - 안 쓰는 값의 편차까지 보여주면 오히려 헷갈린다.
                n_similar_thk = predicted.get('n_similar_thk')
                # 2026-09-07: 참조 칸이 학습 총량/편차/근거예시까지 다 실려서
                # 너무 길다는 실사용 피드백(도경님) - "어느 조합을 참고했는지"
                # 정도만 남기고 편차 수치(_format_uncertainty)는 뺀다.
                # 단, 근거 예시(_format_examples, 근사값 3개)는 다시 보여달라는
                # 후속 요청(2026-09-07)이 있어 그대로 이어붙인다. 함수 자체는
                # 지우지 않는다 - 나중에 상세 정보를 별도 칸/메모로 다시
                # 보여줘야 할 때 그대로 쓸 수 있음.
                if n_similar_thk is not None:
                    combo_note = f"이 조합 실측 {predicted.get('n_similar', '?')}건(같은 두께 {n_similar_thk}건) 참고"
                else:
                    combo_note = f"이 조합 실측 {predicted.get('n_similar', '?')}건 참고"
                ex_note = _format_examples(predicted.get('similar_examples'))
                source_note = f"[ML예측] {combo_note}, 신뢰도 {predicted.get('confidence', '?')}{ex_note}"

                # ── 다펄스 판정 (2026-09-03) ────────────────────────────
                # server/ml.py의 다펄스 분류기(차종 단위 검증 98.0%, 더미
                # 76.5%)가 이 조합을 다펄스로 판단했으면, current/time_cy는
                # 아예 안 준다 - 그 값은 단일통전 행으로만 학습된 숫자라 이
                # 조합엔 처음부터 못 쓰는 값이다("없는 조건 지어내지 않음" 원칙).
                # 가압력만 그대로 쓴다 - 통전방식과 무관한 기계적 값이라
                # 다펄스 여부에 영향을 안 받는다.
                if predicted.get('pulsed'):
                    # 2026-09-07 추가: 다펄스 전용 전류/반복횟수 후보 참고
                    # 문구를 pulse_note에 이어붙인다(_format_pulse_hint()
                    # 참고). 1~4통전 칸 자체는 여전히 비운다(pulses=()) -
                    # 참고치가 생겼다고 그걸 확정값처럼 셀에 박아넣지는
                    # 않는다는 원칙은 그대로 유지.
                    hint_note = _format_pulse_hint(predicted.get('pulse_hint'))
                    result.condition = WeldCondition(
                        pulses=(),
                        force=force,
                        squeeze=squeeze,
                        panel_count=len(panels),
                        subtotal=result.subtotal or 0.0,
                        source_weld_no=weld_no,
                        origin=ORIGIN_PREDICTED,
                        source_file=source_note,
                        pulsed=True,
                        pulse_note=(predicted.get('pulse_note')
                                   or '다펄스 조건 추정 - 실무자 확인 필요') + hint_note,
                    )
                    result.status = PREDICTED_PULSE
                    return result

                # 1통전(디폴트) + 2통전(ML 예측) 순서로 담는다. generate_report가
                # 이 순서대로 1통전 칸·2통전 칸에 넣는다 - 펄스가 1개뿐이면
                # 2통전 칸에 넣도록 그쪽에서 따로 처리한다(예전에 ML 예측값이
                # 1통전 칸에 찍히던 버그를 되살리지 않기 위함).
                if current is not None and time_cy is not None:
                    pulses = ((DEFAULT_PULSE1_CURRENT, DEFAULT_PULSE1_TIME_CY),
                              (current, time_cy))
                else:
                    pulses = ()
                result.condition = WeldCondition(
                    pulses=pulses,
                    force=force,
                    squeeze=squeeze,
                    panel_count=len(panels),
                    subtotal=result.subtotal or 0.0,
                    source_weld_no=weld_no,
                    origin=ORIGIN_PREDICTED,
                    # n_similar/confidence: 서버가 이 재질조합(mat1~mat4)을 학습
                    # 데이터에서 몇 번 봤는지 - 0건이면 한 번도 못 본 조합에 대한
                    # 외삽이라는 뜻. 담당자가 결과 엑셀의 "출처" 칸만 봐도 이 예측을
                    # 얼마나 믿어야 할지 가늠할 수 있게 그대로 노출한다(2026-08-26).
                    # 구모델이면 서버가 이 필드를 아예 안 줄 수 있어 .get()으로 방어.
                    source_file=source_note,
                )
                result.status = PREDICTED
                return result

            result.status = NO_CONDITION

            return result


        # ------------------------------------------------------------------
        # 정확일치 성공
        # ------------------------------------------------------------------

        result.condition = condition
        result.status = OK

        return result


    def lookup(
        self,
        weld_no,
    ) -> LookupResult:
        """용접번호 또는 계열번호 하나를 일반 조회한다."""

        # 엑셀 셀에서 숫자 형식으로 들어온 경우까지 고려해
        # 항상 문자열로 정규화한다.
        weld_no = (
            str(weld_no).strip()
            if weld_no is not None
            else ''
        )

        point = find_weld_point(
            weld_no,
            self.weld_points,
        )

        series = ''


        # ------------------------------------------------------------------
        # 전체 이름 정확일치 실패 시 계열번호 검색
        # ------------------------------------------------------------------

        if point is None:

            point, series_status = (
                find_weld_point_by_series(
                    weld_no,
                    self.all_points,
                )
            )

            if point is None:

                if (
                    series_status
                    == SERIES_AMBIGUOUS
                ):
                    return LookupResult(
                        weld_no=weld_no,
                        status=AMBIGUOUS_SERIES,
                    )

                return LookupResult(
                    weld_no=weld_no,
                    status=NO_WELD_POINT,
                )

            series = (
                weld_point_no(
                    point.weld_name
                )
                or ''
            )


        result = self._resolve_and_match(
            point.weld_name
            or point.weld_no,
            point.panels,
        )

        result.weld_point = point
        result.series = series

        return result


    def lookup_for_spec(
        self,
        weld_no: str,
        spec_name: str,
    ):
        """지정한 사양에서 실제로 존재하는 판넬조합만 선택하여 조회한다.

        REL_SURFACE로 확정된 조합은 그대로 사용한다.

        거리/좌표 기반으로 여러 판넬이 겹쳐 있는 경우에는
        사양표 + Type402 구조정보를 이용해서 해당 사양의 실제 판넬만 고른다.

        반환:
            (LookupResult 또는 None, 판넬 선택 근거 문자열)

        None이면 해당 용접점은 그 사양에서 존재하지 않는 것으로 처리한다.
        """

        if self.specs is None:
            raise ValueError(
                'spec_xlsx를 지정한 '
                'WeldConditionLookup에서만 '
                '쓸 수 있습니다.'
            )


        weld_no = (
            str(weld_no).strip()
            if weld_no is not None
            else ''
        )

        point = find_weld_point(
            weld_no,
            self.weld_points,
        )

        series = ''


        # ------------------------------------------------------------------
        # 전체 용접번호가 아니고 계열번호만 입력된 경우
        # ------------------------------------------------------------------

        if point is None:

            point, series_status = (
                find_weld_point_by_series(
                    weld_no,
                    self.all_points,
                )
            )

            if point is None:

                if (
                    series_status
                    == SERIES_AMBIGUOUS
                ):
                    return (
                        None,
                        AMBIGUOUS_SERIES,
                    )

                return (
                    None,
                    NO_WELD_POINT,
                )

            series = (
                weld_point_no(
                    point.weld_name
                )
                or ''
            )


        # ------------------------------------------------------------------
        # 용접점 이름에서 예상 겹수 읽기
        #
        # 예:
        #   ..._GN2_0001 -> 2겹
        #   ..._GN3_0001 -> 3겹
        #   ..._SF2_0001 -> 2겹
        # ------------------------------------------------------------------

        expected_count = None

        weld_name = (
            point.weld_name
            or point.weld_no
            or ''
        )

        name_parts = str(
            weld_name
        ).split('_')

        if len(name_parts) >= 2:

            count_token = (
                name_parts[-2]
            )

            if (
                count_token
                and count_token[-1].isdigit()
            ):
                expected_count = int(
                    count_token[-1]
                )


        # ------------------------------------------------------------------
        # KSJ - 77타점 검증에 사용된 핵심 호출부
        #
        # 여기서 아래 4개를 제거하면 안 된다.
        #
        #   assy_to_parts
        #   assy_variants
        #   weld_name
        #   weld_context
        #
        # Type402 ASSY family와 용접점 구조를 함께 사용해
        # 사양별 실제 판넬을 선택한다.
        # ------------------------------------------------------------------

        selected, method = (
            spec_filter.choose_panels_for_spec(
                point.panels,
                spec_name,
                self.specs,
                expected_count=expected_count,
                assy_to_parts=self.assy_to_parts,
                assy_variants=self.assy_variants,
                weld_name=weld_name,
                weld_context=self.weld_context,
            )
        )


        if not selected:
            return (
                None,
                method,
            )


        result = self._resolve_and_match(
            point.weld_name
            or point.weld_no,
            selected,
        )

        result.weld_point = point
        result.series = series
        result.panel_method = method

        return (
            result,
            method,
        )


def format_result(
    result: LookupResult,
) -> str:
    """CLI 조회 결과를 사람이 읽기 쉬운 문자열로 만든다."""

    lines = [
        f'용접번호 : {result.weld_no}'
        + (
            f'  ({result.series})'
            if result.series
            else ''
        )
    ]


    # ----------------------------------------------------------------------
    # 용접번호 없음
    # ----------------------------------------------------------------------

    if result.status == NO_WELD_POINT:

        lines.append(
            '  -> 용접점 DB에 없는 번호입니다. '
            '번호를 확인하거나 도면 추출 데이터를 갱신하세요.'
        )

        return '\n'.join(lines)


    # ----------------------------------------------------------------------
    # 판넬
    # ----------------------------------------------------------------------

    lines.append(
        f'판넬조합 : '
        f'{result.panel_count}겹'
    )

    for index, panel in enumerate(
        result.panels,
        start=1,
    ):

        if panel.is_resolved:

            lines.append(
                f'  PNL{index} : '
                f'{panel.part_no}  |  '
                f'{panel.material}  |  '
                f'{panel.thickness:.2f}mm  '
                f'(출처: {panel.source})'
            )

        else:

            lines.append(
                f'  PNL{index} : '
                f'{panel.part_no}  |  '
                f'재질/두께 확인 필요'
            )


    if result.subtotal is not None:

        lines.append(
            f'총두께   : '
            f'{result.subtotal:.2f}mm'
        )


    if result.spec_matches:

        lines.append(
            '성립 사양 : '
            + ', '.join(
                result.spec_matches
            )
        )


    # ----------------------------------------------------------------------
    # 거리상 의심 판넬
    # ----------------------------------------------------------------------

    for panel in result.far_panels:

        lines.append(
            f'  ! PNL{panel.panel_no} '
            f'({panel.part_number}) '
            f'Shell 최소거리 '
            f'{panel.distance}mm '
            f'- 실제 접합 판넬인지 확인 필요'
        )


    # ----------------------------------------------------------------------
    # 조건 있음
    #
    # 승인조건 또는 ML 조건 모두 WeldCondition 형태로 들어온다.
    # ----------------------------------------------------------------------

    if result.condition is not None:

        condition = result.condition

        lines.append(
            '용접조건 :'
        )

        if condition.squeeze is not None:

            lines.append(
                f'  스퀴즈 : '
                f'{condition.squeeze}CY'
            )

        if condition.pulsed:

            lines.append(
                f'  ⚠ {condition.pulse_note}'
            )

        for index, (
            current,
            cycles,
        ) in enumerate(
            condition.pulses,
            start=1,
        ):

            lines.append(
                f'  {index}통전 : '
                f'{current}kA / '
                f'{cycles}CY'
            )


        lines.append(
            f'  가압력 : '
            f'{condition.force}kgf'
        )


        lines.append(
            f'  출처   : '
            f'[{condition.origin}] '
            f'참조 용접번호 '
            f'{condition.source_weld_no}'
        )


        if condition.is_approved:

            lines.append(
                '  → 실제 승인조건 재사용 - '
                '담당자 최종 확인 필요'
            )
        else:

            lines.append(
                f'  → 경고: '
                f'{condition.origin} 데이터입니다. '
                f'승인조건이 아니므로 '
                f'그대로 쓰면 안 됩니다'
            )


    # ----------------------------------------------------------------------
    # 유사조건
    # ----------------------------------------------------------------------

    elif (
        result.status == SIMILAR
        and result.candidates
    ):

        lines.append(
            f'용접조건 : '
            f'{result.status} '
            f'(정확일치 없음)'
        )

        for (
            distance,
            confidence,
            key,
            condition,
        ) in result.candidates:

            lines.append(
                f'  유사후보 : '
                f'{describe_key(key)}  '
                f'(신뢰도 '
                f'{confidence:.0%}, '
                f'참조 '
                f'{condition.source_weld_no})'
            )


        lines.append(
            '  → 자동 확정 아님 - '
            '담당자가 직접 비교 후 선택'
        )


    else:

        lines.append(
            f'용접조건 : '
            f'{result.status}'
        )


    return '\n'.join(lines)


if __name__ == '__main__':

    parser = argparse.ArgumentParser(
        description='용접번호 하나를 조회한다.'
    )

    parser.add_argument(
        'weld_no',
        help=(
            '도면 용접번호 '
            '(예: W720_65130_SP6_GN2_0001)'
        ),
    )

    add_source_options(
        parser
    )

    args = parser.parse_args()

    check_inputs(
        args
    )


    lookup = WeldConditionLookup(
        args.points,
        args.master,
        args.conditions,
        spec_xlsx=args.spec,
        similar_threshold=args.similar,
    )


    print(
        format_result(
            lookup.lookup(
                args.weld_no
            )
        )
    )