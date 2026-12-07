"""용접번호 목록 -> 용접조건표 엑셀 자동 생성 (배치 실행).

lookup.py가 용접번호 하나를 조회한다면, 이쪽은 용접점 DB에 있는 용접번호
전체(또는 지정한 목록)를 훑어서 엑셀 용접조건표를 만든다.

사용법:
    python generate_report.py <출력 xlsx>                 # 용접점 DB 전체
    python generate_report.py <출력 xlsx> <용접번호> ...   # 지정한 번호만
"""
import argparse
import csv
import os
import re
import shutil
import stat
import sys

if sys.platform == 'win32' and sys.stdout is not None:
    # PyInstaller windowed(console=False) 빌드에서는 콘솔이 없어 stdout/stderr가
    # None이라 reconfigure 호출 자체가 AttributeError로 죽는다(실제로 겪음) -
    # 콘솔이 있을 때만(CLI로 직접 실행) 인코딩을 맞춘다.
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

import openpyxl
from copy import copy
from openpyxl.styles import PatternFill

from openpyxl.utils import get_column_letter as _L

from cli import add_source_options, check_inputs
from columns import resolve_columns, first_data_row as _template_first_data_row, _normalize_series
from lookup import (WeldConditionLookup, OK, MATERIAL_UNKNOWN, NO_CONDITION,
                    NO_WELD_POINT, SIMILAR, AMBIGUOUS_SERIES, PREDICTED,
                    PREDICTED_PULSE, NO_CONDITION_LOW_CONF)
from matcher import describe_key
from weld_point_db import (weld_point_no, find_weld_point, find_weld_point_by_series,
                           SERIES_AMBIGUOUS)
import image_manager
import spec_filter
import server_client

if getattr(sys, 'frozen', False):
    # PyInstaller로 묶으면 이 모듈의 __file__이 condition_engine/ 없이
    # 번들 루트로 납작해진다(pathex로 top-level 모듈처럼 임포트되므로) -
    # 그래서 '..'로 한 칸 올라가면 실제 데이터 위치(_internal/data/raw)보다
    # 한 칸 더 위를 가리키게 된다(실제로 겪음 - 빌드본에서 템플릿을
    # 못 찾는다고 나왔었다). sys._MEIPASS가 그 번들 루트(_internal)다.
    _DATA_ROOT = os.path.join(sys._MEIPASS, 'data')
else:
    _HERE = os.path.dirname(os.path.abspath(__file__))
    _DATA_ROOT = os.path.join(_HERE, '..', 'data')
TEMPLATE_PATH = os.path.join(_DATA_ROOT, 'raw', 'weld_condition_template.xlsx')

FIRST_DATA_ROW = 5
FORMAT_REF_ROW = 34      # 템플릿에 서식이 살아있는 마지막 행

_NO_FILL = PatternFill(fill_type=None)


def export_result_sheets_to_csv(wb, output_xlsx, output_dir=None):
    """최종 결과 workbook의 모든 시트를 검증용 CSV로 함께 저장한다.

    원본 xlsx는 그대로 유지하고, 기본 저장 위치는 다음과 같다.

        <결과 xlsx 폴더>/
            csv_debug/
                <결과 xlsx 파일명>/
                    <시트명>.csv
                    ...

    같은 결과 파일을 다시 생성하면 해당 결과의 CSV 폴더 안에 있던 이전
    CSV만 먼저 지운 뒤 현재 workbook의 시트들을 다시 저장한다. 다른 결과
    파일의 CSV 폴더는 건드리지 않는다.

    CSV는 엑셀 서식/이미지를 보존하는 용도가 아니라 결과 검증용이다.
    PNL 칸이 이미지인 경우 셀 값은 비어 있을 수 있지만, 이 프로그램이
    별도로 쓰는 '판넬 조합', '용접점 정보', '겹수', '사양 필터 로그',
    '매칭 안됨' 등의 셀 값은 그대로 CSV에 남는다.

    CSV 저장 실패가 최종 xlsx 생성 자체를 실패시키지는 않도록 경고만 출력한다.
    반환값은 정상 저장된 CSV 경로 목록이다.
    """
    try:
        output_xlsx = os.path.abspath(str(output_xlsx))
        result_dir = os.path.dirname(output_xlsx)
        result_name = os.path.splitext(os.path.basename(output_xlsx))[0]

        if output_dir is None:
            output_dir = os.path.join(
                result_dir,
                'csv_debug',
                result_name,
            )

        os.makedirs(output_dir, exist_ok=True)

        # 같은 결과를 다시 만들었을 때 이미 사라진 옛 시트 CSV가 남지 않게
        # 이 결과 폴더의 CSV만 정리한다.
        for old_name in os.listdir(output_dir):
            old_path = os.path.join(output_dir, old_name)
            if os.path.isfile(old_path) and old_name.lower().endswith('.csv'):
                try:
                    os.remove(old_path)
                except OSError:
                    pass

        exported = []
        used_names = set()

        for ws in wb.worksheets:
            # Windows 파일명 금지 문자를 제거한다.
            safe_name = re.sub(r'[\\/:*?"<>|]', '_', str(ws.title)).strip()
            safe_name = safe_name.rstrip('. ')
            if not safe_name:
                safe_name = 'Sheet'

            # 서로 다른 시트명이 파일명 정규화 후 같아지는 경우 충돌 방지.
            base_name = safe_name
            suffix = 2
            while safe_name.upper() in used_names:
                safe_name = f'{base_name}_{suffix}'
                suffix += 1
            used_names.add(safe_name.upper())

            csv_path = os.path.join(output_dir, f'{safe_name}.csv')

            with open(
                csv_path,
                'w',
                newline='',
                encoding='utf-8-sig',
            ) as f:
                writer = csv.writer(f)

                # 템플릿은 뒤쪽 빈 행까지 서식이 잡혀 있는 경우가 많다.
                # 내부 빈 행은 보존하되, 맨 뒤의 완전 빈 행은 CSV에 쓰지 않아
                # 검증 파일 크기를 불필요하게 키우지 않는다.
                pending_empty_rows = []

                for row in ws.iter_rows(values_only=True):
                    values = [
                        '' if value is None else value
                        for value in row
                    ]

                    # 행 오른쪽의 완전 빈 셀은 제거해 CSV 크기를 줄인다.
                    while values and values[-1] == '':
                        values.pop()

                    if values and any(value != '' for value in values):
                        for empty_row in pending_empty_rows:
                            writer.writerow(empty_row)
                        pending_empty_rows.clear()
                        writer.writerow(values)
                    else:
                        pending_empty_rows.append([])

            exported.append(csv_path)
            print(f'[CSV 저장] {ws.title} -> {csv_path}')

        print(
            f'[CSV 변환 완료] {len(exported)}개 시트 -> {output_dir}'
        )
        return exported

    except Exception as exc:
        print(
            f'[경고] 결과 CSV 변환 실패: {exc}',
            file=sys.stderr,
        )
        return []



def _clear_data_rows(ws, first=None):
    """값과 배경색을 전부 지운다.

    템플릿의 실제 데이터 밖 여분 행(5행부터 끝까지, 지금 템플릿은 514행)에
    분홍/노랑/초록 같은 색이 미리 칠해져 있는 경우가 있다(예시/범례용으로
    보임) - 값만 지우고 색은 안 지우면, 우리가 실제로 안 쓰는 행(데이터가
    140개인데 템플릿은 514행)에 그 색이 그대로 남아 결과물에 다 색칠된
    빈 줄로 나온다(실제로 겪음). 상태별로 우리가 따로 색을 칠하던 것도
    뺐다(_apply_row_format이 템플릿 기준행 서식을 그대로 복사하므로 그게
    최종 색이 된다) - 최종 용접조건표는 제공받은 템플릿 양식 그대로여야
    한다는 요청에 따름.

    FORMAT_REF_ROW(서식 기준행)는 배경색을 안 지운다 - 이 지우는 범위
    (5행부터)에 기준행도 포함되는데, 색까지 지워버리면 _apply_row_format이
    복사할 원본 색 자체가 없어져서 데이터 행이 전부 무채색으로 나온다
    (실제로 겪음 - "셀 색이 자꾸 빠진다"). 값은 예시 데이터일 수 있으니
    그대로 지운다.
    """
    from openpyxl.cell.cell import MergedCell
    # 표가 5행에서 시작한다고 단정하면, 위에 제목/설명 줄이 더 붙어 있는
    # 양식에서 헤더를 지워버린다(실제로 겪음 - 헤더 7칸이 날아갔다).
    # 실제 시작 행을 헤더에서 찾고, 서식 기준행도 같은 폭만큼 민다.
    first = first or _template_first_data_row(ws)
    ref = FORMAT_REF_ROW + (first - FIRST_DATA_ROW)
    for r in range(first, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            # 병합된 칸의 비앵커 셀은 값이 읽기전용이라 대입하면 죽는다.
            # 데이터 행에 병합이 있는 템플릿을 올리면 여기서 바로 크래시했다.
            if isinstance(cell, MergedCell):
                continue
            cell.value = None
            if r != ref:
                cell.fill = _NO_FILL


def _apply_row_format(ws, last_row, min_height=None, first=None):
    """데이터 행 서식을 전 구간 동일하게 맞춘다(템플릿은 34행까지만 서식 보유).

    min_height: 이미지가 들어간 행이 있으면 그만큼 높이를 확보한다.
    first: 데이터 시작 행. 안 주면 헤더에서 찾는다 - 표가 아래로 밀린
           양식에서 5행부터 서식을 덮어쓰지 않도록.
    """
    first = first or _template_first_data_row(ws)
    if last_row < first:
        return
    ref = FORMAT_REF_ROW + (first - FIRST_DATA_ROW)
    ref = ref if ref <= ws.max_row else last_row
    height = ws.row_dimensions[ref].height
    if min_height is not None:
        height = max(height or 0, min_height)
    for r in range(first, last_row + 1):
        ws.row_dimensions[r].height = height
        for c in range(1, ws.max_column + 1):
            src, dst = ws.cell(row=ref, column=c), ws.cell(row=r, column=c)
            dst.font, dst.fill = copy(src.font), copy(src.fill)
            dst.border, dst.alignment = copy(src.border), copy(src.alignment)
            dst.number_format = src.number_format


def _warn_conflicts(lookup):
    """같은 판넬조합에 조건이 여러 개인 것을 조합 단위로 한 번씩 알린다.

    예전엔 병합이 일어난 횟수만큼 "0001 vs 0001 -> 0001 값 사용"처럼 찍혔다.
    조건표에 같은 계열 번호가 여러 번 적혀 있으면 양쪽이 같은 번호로 보여
    뭐가 뭔지 알 수 없고, 조건 3개짜리 조합은 경고가 2줄로 쪼개져 나왔다.
    게다가 이제는 먼저 온 값을 쓰지 않고 항목별 중앙값을 쓰므로
    "-> 0001 값 사용"이 사실과 다르다(실제로 지적받음).

    조합이 무엇이고 조건이 몇 건이며 최종적으로 어떤 값이 들어갔는지를
    한 줄로 보여준다.
    """
    if not getattr(lookup, 'conflicts', None):
        return
    grouped = {}
    for key, weld_a, weld_b in lookup.conflicts:
        seen = grouped.setdefault(key, [])
        for w in (weld_a, weld_b):
            if w not in seen:
                seen.append(w)
    for key, welds in grouped.items():
        cond = (getattr(lookup, 'condition_db', None) or {}).get(key)
        n = len(cond.variants) if cond is not None and cond.variants else len(welds)
        detail = ''
        if cond is not None and cond.pulses:
            cur, cy = cond.pulses[0]
            detail = f' -> 1통전 {cur}kA {cy}CY, 가압력 {cond.force} (항목별 중앙값)'
        print(f'[경고] 동일 판넬조합에 조건 {n}건: {describe_key(key)}'
              f' / 참조 용접번호 {", ".join(welds)}{detail}', file=sys.stderr)


def _copy_template(template_path, output_xlsx):
    """템플릿을 결과 파일로 복사한다.

    shutil.copy는 원본의 권한 비트까지 가져온다 - 실무자가 읽기전용 파일을
    올리면 복사본도 읽기전용이 되어 정작 저장할 때 PermissionError로 죽는다
    (실제로 겪음). 복사 뒤 쓰기 권한을 열어 준다.
    """
    shutil.copy(template_path, output_xlsx)
    try:
        os.chmod(output_xlsx, os.stat(output_xlsx).st_mode | stat.S_IWUSR)
    except OSError:
        pass          # 권한을 못 바꿔도 저장 자체는 시도해 본다


def _put(ws, row, col, value):
    """열이 없는 양식이면 조용히 건너뛴다."""
    if col:
        ws.cell(row=row, column=col).value = value


# 실무자가 올린 템플릿에 원래 없어서 자동으로 만들어 넣는 칸들
# (cols 딕셔너리 키, 헤더에 적을 라벨) - "권수비" 칸 옆에 이 순서대로 삽입된다.
_AUTO_COLUMNS = [
    ('note', '비고'),
    ('cond_status', '용접 조건'),
    ('cond_ref', '용접점 참조'),
    ('panel_method', '판넬 조합\n분류 방식'),
    ('weld_info', '용접점 정보'),
    ('combo', '판넬 조합'),
    ('panel_count', '겹수'),
]

# 용접 조건 칸에 쓰는 세 가지 상태. 비고에 문장으로 섞여 있으면 실무자가
# 걸러 보기 어려워서 독립 열로 뺐다(요청받음).
COND_MATCH = '일치'          # 판넬조합이 조건 DB와 정확히 일치
COND_REVIEW = '검토 필요'     # 같은 조합에 조건이 여러 개 -> 항목별 중앙값으로 메움
COND_UNKNOWN = '미확인'       # 조건을 못 찾음 -> 값 칸은 비워 둔다
COND_PREDICTED = 'ML 예측'    # 정확일치/유사조건 모두 없어서 팀 서버 ML이 추정한 값 - 확정 아님
# 2026-09-03 추가. COND_PREDICTED와 다른 문구로 분리한 이유: 이 행은 2통전
# 전류/시간 칸이 비어 있다(원래 값이 없어서가 아니라 다펄스 조합이라 안 준
# 것) - 담당자가 COND_PREDICTED와 같은 걸로 착각해 "값이 왜 비었지, 버그인가"
# 하고 넘기면 안 되므로 '다펄스' 글자를 문구 자체에 넣어 필터로도 걸리게 한다.
COND_PREDICTED_PULSE = 'ML 예측(다펄스)'   # 다펄스 조합 - 전류/시간 미제공, 실무자 확인 필수
# 2026-09-04 추가. lookup.py가 confidence '낮음'인 ML예측을 아예 값 없이
# NO_CONDITION_LOW_CONF로 돌려준다 - COND_UNKNOWN과 다른 문구로
# 두는 이유는 위 COND_PREDICTED_PULSE와 같다: "정말 아무 근거도 없음"과
# "ML이 시도는 했으나 못 믿을 수준이라 뺐음"은 담당자에게 다른 정보다.
COND_PREDICTED_LOW_CONF = 'ML 예측(신뢰도 낮음-미표시)'

# 판넬조합을 무엇으로 정했는지. extraction 의 source 값을 실무 용어로 옮긴다.
_PANEL_METHOD_LABEL = {
    'rel_surface': 'REL SURFACE',
    'surface': '거리기반',
    'coord': '좌표기반',
    'mirror': '좌표기반',
    'folder': '폴더기반',
    'structure': 'IGES 그룹',
}
PANEL_METHOD_NONE = '사양표 입력 필수'   # 매칭 불가 - 정보를 가져오지 않는다


_SCALAR_COL_KEYS = ('process', 'seq', 'lh', 'rh', 'subtotal', 'squeeze',
                   'panel_count', 'force', 'hold', 'ratio', 'combo', 'note', 'weld_info',
                   'cond_status', 'cond_ref', 'panel_method')


def _shift_cols_from(cols, pos):
    """열을 pos 자리에 새로 끼워 넣은 뒤, cols에 이미 들어있던 다른 칸
    번호들을 그만큼 밀어준다.

    ws.insert_cols(pos)는 시트의 실제 셀만 오른쪽으로 밀 뿐, 이미 계산해둔
    cols 딕셔너리(예: note=31)는 그대로라 실제 칸이랑 어긋난다 - 처음엔
    이걸 안 챙겨서 새로 넣은 칸에 엉뚱한 값이 써지는 버그가 났다(실제로
    겪음 - 겹수 칸에 판넬조합 값이 들어감). pos 이상인 번호는 전부 +1.
    """
    for key in _SCALAR_COL_KEYS:
        if cols.get(key) is not None and cols[key] >= pos:
            cols[key] += 1
    for key in ('panels', 'materials', 'thicknesses'):
        cols[key] = [c + 1 if c >= pos else c for c in cols[key]]
    cols['pulses'] = [(c + 1 if c >= pos else c, t + 1 if t >= pos else t)
                      for c, t in cols['pulses']]
    if cols.get('last_col') is not None and cols['last_col'] >= pos:
        cols['last_col'] += 1


def _insert_col_safely(ws, pos):
    """ws.insert_cols(pos)를 쓰되, 기존 병합 범위(예: 판넬조합 헤더의
    2~4행 병합)가 밀리면서 깨지는 걸 직접 바로잡는다.

    openpyxl의 insert_cols는 셀 값/서식은 밀어주지만, 이미 있던 병합
    범위 여러 개가 밀림 지점 오른쪽에 연달아 있으면 서로 겹쳐 쓰며 하나가
    사라지는 경우를 실제로 겪었다(권수비 다음에 칸을 하나 끼워 넣었더니
    원래 있던 겹수 헤더의 병합이 없어짐). 그래서 기존 병합을 전부 직접
    풀어뒀다가, insert_cols가 끝난 뒤 pos 이상인 범위만 우리가 직접
    +1 해서 다시 합친다 - openpyxl의 자동 처리에 기대지 않는다.
    """
    saved = [(r.min_row, r.min_col, r.max_row, r.max_col)
            for r in list(ws.merged_cells.ranges)]
    for min_row, min_col, max_row, max_col in saved:
        ws.unmerge_cells(start_row=min_row, start_column=min_col,
                        end_row=max_row, end_column=max_col)

    ws.insert_cols(pos)

    for min_row, min_col, max_row, max_col in saved:
        if min_col >= pos:
            min_col += 1
        if max_col >= pos:
            max_col += 1
        ws.merge_cells(start_row=min_row, start_column=min_col,
                      end_row=max_row, end_column=max_col)


def _ensure_extra_columns(ws, cols):
    """비고/용접점 정보/판넬조합/겹수 칸이 템플릿에 없으면 "권수비"(ratio)
    칸 바로 옆에 새로 만들어 넣는다(실제로 이 칸들이 아예 없는 템플릿을
    받아봤다 - 요청받음). 권수비 칸도 없으면 표 맨 끝에 붙인다. cols를
    그 자리에서 갱신해서, 이 함수를 부른 뒤로는 새로 넣은 칸도 곧바로
    _write_result_row()가 쓸 수 있게 한다.

    "용접점 정보"는 우리가 새로 만드는 칸이라(예전 템플릿 어디에도 없던
    개념) cols에 원래 키 자체가 없다 - resolve_columns()가 안 채워주므로
    여기서 처음 생긴다.

    새로 넣은 칸은 옆(권수비) 칸의 서식·너비·헤더 병합 범위를 그대로
    복사해서 맞춘다 - insert_cols()가 만드는 칸은 기본(무서식) 상태라
    안 맞추면 테두리도 없이 옆 칸이랑 다르게 보인다(실제로 지적받음).
    """
    anchor = cols.get('ratio') or cols['last_col']
    # 헤더 라벨을 쓸 행 - last_header_row(표 전체 헤더가 끝나는 행)가 아니라
    # "권수비" 라벨이 실제로 적힌 행을 찾아 맞춘다. 권수비 같은 단순 칸은
    # 보통 상단 행에 혼자 있고, last_header_row는 PNL①~④처럼 여러 줄짜리
    # 헤더 때문에 더 아래로 밀려 있는 경우가 많다 - 그대로 쓰면 새 헤더가
    # 권수비보다 두 줄 아래에 붙어 뜬금없어 보인다(실제로 확인함).
    header_row = cols['last_header_row'] or 2
    for row in range(1, cols['last_header_row'] + 1 if cols['last_header_row'] else 2):
        if ws.cell(row=row, column=anchor).value not in (None, ''):
            header_row = row
            break

    # 권수비 헤더가 여러 행에 걸쳐 병합돼 있으면(단순 칸은 보통 그렇다 -
    # 예: 2~4행이 하나로 합쳐진 "권수비") 새 칸도 같은 범위로 병합해야
    # 옆 칸이랑 높이/줄맞춤이 안 어긋난다(실제로 지적받음 - "겹수도 3개
    # 셀이 합쳐져있는데 안 됐잖아").
    merge_first_row, merge_last_row = header_row, header_row
    for merged_range in ws.merged_cells.ranges:
        if (merged_range.min_col <= anchor <= merged_range.max_col
                and merged_range.min_row <= header_row <= merged_range.max_row):
            merge_first_row, merge_last_row = merged_range.min_row, merged_range.max_row
            break

    anchor_letter = _L(anchor)
    anchor_width = ws.column_dimensions[anchor_letter].width

    pos = anchor + 1
    for key, label in _AUTO_COLUMNS:
        newly_inserted = not cols.get(key)
        if not newly_inserted:
            pos = max(pos, cols[key] + 1)   # 이미 있는 칸이면 그 오른쪽부터 이어 붙인다
        else:
            _insert_col_safely(ws, pos)
            _shift_cols_from(cols, pos)

            if merge_last_row > merge_first_row:
                ws.merge_cells(start_row=merge_first_row, start_column=pos,
                              end_row=merge_last_row, end_column=pos)
            ws.cell(row=merge_first_row, column=pos).value = label
            cols[key] = pos

        # 권수비 칸의 각 행 서식을 그대로 복사한다 - 헤더뿐 아니라 데이터
        # 구간도(업로드 템플릿을 그대로 쓰는 모드는 나중에 서식을 다시
        # 입히는 단계가 없어서, 여기서 안 맞추면 기본 스타일 그대로 남는다).
        # 이미 있던 칸(다른 실행에서 먼저 생겼거나 팀원 커밋에서 새로 늘어난
        # 칸들 사이에 낀 칸)이어도 매번 다시 맞춘다 - "이미 있으니 건드리지
        # 않는다"로 두면, 그 칸이 생겼을 당시엔 없던 이웃 칸(예: 판넬조합
        # 분류방식)이 나중에 추가되면서 서식 기준이 바뀌어도 옛 칸엔 반영이
        # 안 돼 테두리가 빠진 것처럼 보인다(실제로 겪음).
        col_idx = cols[key]
        for row in range(1, ws.max_row + 1):
            src = ws.cell(row=row, column=anchor)
            dst = ws.cell(row=row, column=col_idx)
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format
        if anchor_width is not None:
            ws.column_dimensions[_L(col_idx)].width = anchor_width

        if newly_inserted:
            pos += 1


# 도면에서 아예 못 찾은 경우(용접번호/계열 번호 자체를 못 찾음). 이건
# "판넬조합은 찾았는데 재질/조건을 못 찾음"(MATERIAL_UNKNOWN/NO_CONDITION)
# 과는 다르다 - 저건 실제 판넬조합 데이터가 있으니 메인 시트에 그대로
# 두지만, 이건 애초에 그 계열 번호에 해당하는 용접점이 도면에 없다는
# 뜻이라 메인 시트에 임의로 한 줄 채우지 않고 따로 모은다.
UNMATCHED_STATUSES = {NO_WELD_POINT, AMBIGUOUS_SERIES}

# 용접번호 명명 규칙 위반(이름이 말하는 겹수와 실제로 찾은 판넬 수가 다름).
PANEL_COUNT_MISMATCH = '겹수 불일치 - 제외'


def _implied_panel_count(weld_no):
    """용접번호 명명 규칙에서 겹수를 유추한다.

    맨 끝 일련번호 바로 앞 토큰(밑줄 구분, 앞에 토큰이 몇 개든 무관)의
    마지막 글자가 겹수를 나타낸다 - 실제 명명 규칙: ..._SF2_001(2겹),
    ..._SF3_017(3겹), ..._GN2_0288(2겹), ..._GN3_0289(3겹),
    ..._SP2_0004(2겹). 그 자리가 숫자가 아니면(이 규칙을 안 따르는 이름)
    None을 돌려준다 - 모르는 규칙으로 잘못 걸러내지 않기 위해서다.
    """
    if not weld_no:
        return None
    parts = str(weld_no).split('_')
    if len(parts) < 2:
        return None
    token = parts[-2]
    if not token or not token[-1].isdigit():
        return None
    return int(token[-1])


def _panel_count_mismatch(weld_no, panel_count):
    """이름이 암시하는 겹수와 실제로 찾은 판넬 수가 다르면 True.

    사양표로 분류한 부품 조합에서 판넬 조합을 찾을 때, 이름이 2겹
    (...SF2...)이면 2겹 조합만, 3겹이면 3겹 조합만 유효하고 그 외는
    전부 걸러낸다는 게 원래 기준이다(적어도/많아도 둘 다 제외).
    """
    expected = _implied_panel_count(weld_no)
    return expected is not None and panel_count != expected


def _geometry_needs_spec(lookup, result):
    """사양표를 아예 안 넣었는데 조합에 거리기반(REL_SURFACE 아닌) 판넬이
    하나라도 섞여 있으면 True.

    REL_SURFACE는 설계자가 이미 확정한 조합이라 사양표 없이도 믿을 수
    있지만, 거리기반은 원래 사양표로 후보를 좁혀야 검증되는 방식이라
    사양표가 아예 없으면 걸러낼 방법이 없다 - 일부만 REL_SURFACE인
    조합도 나머지가 거리기반이라 마찬가지로 못 믿는다(전부 REL_SURFACE여야
    통과). 이 경우는 "제외 목록"에도 안 남긴다 - 사양표 미입력은 이
    실행 전체에 걸린 조건이라 매 용접점마다 따로 사유를 나열할 일이
    아니라서다(실제로 요청받음).
    """
    if lookup.specs is not None:
        return False
    if result.weld_point is None or not result.weld_point.panels:
        return False
    return not all(p.is_rel_surface for p in result.weld_point.panels)


def _panel_part_numbers(panels):
    """판넬 객체/행 목록에서 품번만 보기 좋게 합친다."""
    values = []
    for panel in panels or ():
        part_no = getattr(panel, 'part_no', None) or getattr(panel, 'part_number', None)
        if part_no:
            values.append(str(part_no))
    return ' + '.join(values)


def _mismatch_detail(result, weld_no):
    """겹수 불일치 원인 확인용 상세정보를 만든다.

    result.panels      : 사양표 적용 후 실제 선택된 판넬
    result.weld_point  : IGES에서 그 용접점 주변에 잡힌 전체 후보 판넬
    """
    expected = _implied_panel_count(weld_no)
    selected = tuple(result.panels or ())
    candidates = tuple(result.weld_point.panels) if result.weld_point is not None else ()
    return (
        expected,
        len(selected),
        _panel_part_numbers(selected),
        len(candidates),
        _panel_part_numbers(candidates),
        getattr(result, 'panel_method', '') or '',
    )


def _write_unmatched_sheet(wb, unmatched):
    """매칭되지 않은 계열 번호와 겹수 불일치 상세를 별도 시트에 정리한다.

    기본 레코드: (계열 번호, 시트, 사유)
    겹수 불일치: (계열 번호, 시트, 사유, 예상 겹수, 실제 겹수,
                  선택 판넬 품번, 후보 판넬 수, 후보 판넬 품번, 선택 방식)
    """
    if not unmatched:
        return
    title = '매칭 안됨'
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title)
    ws.append([
        '계열 번호', '시트', '사유', '예상 겹수', '실제 겹수',
        '선택 판넬 품번', 'IGES 후보 판넬 수', 'IGES 후보 판넬 품번', '판넬 선택 방식'
    ])
    for item in unmatched:
        weld_no, sheet_name, reason = item[:3]
        detail = list(item[3:])
        detail += [''] * (6 - len(detail))
        ws.append([weld_no, sheet_name or '', reason] + detail[:6])
    widths = [16, 20, 24, 12, 12, 42, 18, 55, 22]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[_L(idx)].width = width


# ---------------------------------------------------------------------------
# 사양 필터 검증 로그
# ---------------------------------------------------------------------------
def _join_panel_numbers(panels):
    """PanelRow/PartInfo 목록의 품번을 원본 순서대로 보기 좋게 합친다."""
    values = []
    for panel in panels or ():
        part_no = getattr(panel, 'part_number', None) or getattr(panel, 'part_no', None)
        if part_no:
            values.append(str(part_no))
    return ' + '.join(values)


def _resolve_point_for_log(lookup, weld_no):
    """lookup.lookup_for_spec()과 같은 방식으로 원본 용접점을 찾는다.

    사양 필터에서 최종 결과가 None이 되면 LookupResult가 없어 IGES 원본 후보를
    결과 생성 단계에서 볼 수 없었다. 검증 로그용으로만 동일한 조회를 한 번 더
    수행해 원본 WeldPoint를 확보한다. 조회 결과 자체에는 영향을 주지 않는다.
    """
    text = str(weld_no).strip() if weld_no is not None else ''
    point = find_weld_point(text, lookup.weld_points)
    if point is not None:
        return point, ''
    point, status = find_weld_point_by_series(text, lookup.all_points)
    if point is None:
        if status == SERIES_AMBIGUOUS:
            return None, AMBIGUOUS_SERIES
        return None, NO_WELD_POINT
    return point, ''


def _spec_filter_log_record(lookup, weld_no, spec_name):
    """사양표 적용 전/후 판넬을 한 행짜리 검증 로그로 만든다.

    반환 열:
      사양, 계열 번호, 용접점 정보, 예상 겹수,
      IGES 후보 수/품번, 사양표 통과 수/품번, 사양표 제외 수/품번,
      선택 방식, 판정

    여기서 '제외'는 IGES에서 못 읽은 판넬이 아니라, IGES 후보에는 있었지만
    현재 사양표 필터를 통과하지 못한 판넬을 뜻한다.
    """
    point, lookup_status = _resolve_point_for_log(lookup, weld_no)
    if point is None:
        return (
            spec_name, str(weld_no), '', '',
            0, '', 0, '', 0, '', '', lookup_status,
        )

    weld_name = point.weld_name or point.weld_no or str(weld_no)
    expected = _implied_panel_count(weld_name)
    candidates = list(point.panels or ())

    selected, method = spec_filter.choose_panels_for_spec(
        candidates,
        spec_name,
        lookup.specs,
        expected_count=expected,
        assy_to_parts=getattr(lookup, 'assy_to_parts', None),
        assy_variants=getattr(lookup, 'assy_variants', None),
        weld_name=weld_name,
        weld_context=getattr(lookup, 'weld_context', None),
    )

    # choose_panels_for_spec()은 원본 PanelRow 객체를 그대로 반환한다.
    # 같은 품번이 여러 장 있어도 객체 단위로 비교해야 어느 후보가 빠졌는지
    # 정확히 남길 수 있다.
    selected_ids = {id(p) for p in selected}
    excluded = [p for p in candidates if id(p) not in selected_ids]

    if method in ('NO_SPEC_MATCH', 'REL_SURFACE_NOT_APPLICABLE',
                  'MIXED_NOT_APPLICABLE', 'WELD_BRANCH_NOT_APPLICABLE',
                  'NO_PANELS'):
        # 구조상 다른 사양/옵션 branch 전용인 용접점은 매칭 오류가 아니다.
        # 예: weld_context가 현재 사양과 명시적으로 비호환이면
        # choose_panels_for_spec()이 WELD_BRANCH_NOT_APPLICABLE을 반환한다.
        verdict = '해당 사양 아님'
    elif expected is not None and len(selected) != expected:
        # 사양표가 후보를 제거하지 않았는데도 GN/SF/SP 겹수와 맞지 않는 등
        # 실제 도면 후보 이상 여부를 매칭 안됨 시트와 함께 확인할 수 있게 한다.
        verdict = '겹수 확인 필요'
    elif excluded:
        verdict = '사양표 필터 적용'
    else:
        verdict = '통과'

    return (
        spec_name,
        str(weld_no),
        str(weld_name),
        expected if expected is not None else '',
        len(candidates),
        _join_panel_numbers(candidates),
        len(selected),
        _join_panel_numbers(selected),
        len(excluded),
        _join_panel_numbers(excluded),
        method,
        verdict,
    )


def _write_spec_filter_log_sheet(wb, records):
    """IGES 후보가 사양표에서 어떻게 걸러졌는지 별도 시트에 기록한다."""
    if not records:
        return
    title = '사양 필터 로그'
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title)
    ws.append([
        '사양', '계열 번호', '용접점 정보', '예상 겹수',
        'IGES 후보 판넬 수', 'IGES 후보 판넬 품번',
        '사양표 통과 판넬 수', '사양표 통과 판넬 품번',
        '사양표 제외 판넬 수', '사양표 제외 판넬 품번',
        '판넬 선택 방식', '판정',
    ])
    for record in records:
        ws.append(list(record))

    widths = [20, 14, 42, 12, 18, 55, 20, 55, 20, 55, 22, 20]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[_L(idx)].width = width
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


class TemplateReadError(Exception):
    """용접번호 템플릿을 읽을 수 없을 때 (형식이 다르거나 채워진 행이 없음)."""


_INSTANCE_SUFFIX_RE = re.compile(r'\s*\(\d+\)\s*$')


def _canonical_output_weld_no(value):
    """최종 조건표에 표시/중복판정할 용접번호를 정규화한다.

    CATIA/모드뷰가 같은 용접점 인스턴스에 붙이는 ``(2)``, ``(3)`` 같은
    접미사는 제거한다. 예: ``0001(2)`` -> ``0001``.
    반면 ``0187.1``처럼 점(.)이 붙은 번호는 실제 별도 번호로 유지한다.
    """
    seq = weld_point_no(value)
    text = str(seq or value or '').strip()
    return _INSTANCE_SUFFIX_RE.sub('', text).strip()


def _output_weld_key(value):
    """최종 용접조건표에서 같은 용접번호를 한 번만 쓰기 위한 키.

    전체 도면명(``W720_..._0115``)이 들어와도 실제 조건표에서 사용하는
    맨 뒤 용접번호만 뽑아 비교한다. ``0115``/``115``/``0115(2)``는 같은
    번호로 보고, ``0187.1`` 같은 점(.) 번호는 별도 번호로 유지한다.
    """
    seq = _canonical_output_weld_no(value)
    norm = _normalize_series(seq)
    return norm or str(seq or value or '').strip().upper()


def _dedupe_weld_numbers_for_output(numbers):
    """입력 순서를 유지하면서 같은 용접번호는 최초 1건만 남긴다.

    원본 추출/DB는 건드리지 않고 최종 리포트 작성 직전에만 적용한다.
    따라서 디버깅용 원본 데이터는 그대로 보존된다.
    """
    seen = set()
    out = []
    for value in numbers or ():
        key = _output_weld_key(value)
        if key in seen:
            continue
        seen.add(key)
        out.append(value)
    return out


def read_weld_numbers_from_template(template_xlsx, all_weld_numbers=None):
    """실무자가 채워 올린 용접조건표에서 처리할 용접번호 목록을 읽는다.

    all_weld_numbers: 계열/타점순서 칸이 인식은 되는데(양식은 맞음) 어느
    행에도 실제로 값이 안 채워진 "빈 템플릿"을 올렸을 때 쓸 전체 용접번호
    목록(보통 lookup.all_weld_numbers()). 주면, 빈 템플릿을 에러로 막는
    대신 업로드 파일 양식은 그대로 두고 그 안의 인식된 시트마다 도면
    전체 용접점을 채운다(계열 번호를 안 채운 빈 템플릿을 올려도 기본값
    처럼 전체 처리되게 - 실제로 요청받음). 안 주면(None) 기존처럼 빈
    템플릿은 에러로 막는다.

    같은 양식(헤더 이름으로 찾음)이기만 하면 되고, 나머지 열은 비어 있어도
    된다. 실무자가 채우는 칸은 "타점순서"일 수도 있고, 실제 도면 용접번호
    뒷자리만 적는 "계열"(LH/RH) 칸일 수도 있다 - 실제 조건표는 계열 칸에만
    적혀 있는 경우가 많다(matcher._row_label의 기존 관찰과 동일). 한 행에
    타점순서/계열(LH)/계열(RH)가 각각 독립적으로 채워질 수 있다 - 실제로
    LH와 RH가 같은 행에 동시에 채워진 표를 받아봤다(REINF SIDE OTR 건).
    "먼저 찾은 값 하나만 쓰고 나머지는 무시"하면, 같은 행의 RH 값이
    조회 자체가 안 돼서 실존하는 용접점까지 결과표에서 통째로 빠지는
    문제가 생긴다(실제로 겪음) - 그래서 세 칸 다 값이 있으면 각각 독립된
    항목으로 읽는다. 시트가 여러 개(사양별로 나뉜 양식)면 전부 훑고,
    시트 이름이 "용접조건표"가 아니어도 헤더에서 타점순서/계열 열을 찾을
    수 있으면 그대로 읽는다 - 표 전체가 아래/오른쪽으로 밀려있는 시트도
    columns.first_data_row()가 헤더 위치를 실제로 스캔해서 찾으므로 그대로
    지원된다.

    시트 이름이 사양표의 사양 이름과 같은 표(write_spec_reports가 만드는
    사양별 시트와 같은 이름 체계)라면, write_spec_reports()가 그 시트에서
    온 번호만 해당 사양 시트에 쓸 수 있도록 시트별로도 따로 모아둔다 -
    시트 구분 없이 그냥 다 합쳐버리면, 원래 특정 사양에만 있어야 할
    용접점이 다른 사양 시트에도 나오게 된다(실제로 지적받음).

    반환: (weld_numbers, weld_sides, weld_numbers_by_sheet).
    weld_numbers/weld_sides는 전체 시트를 합친 목록 - 사양별 분리를 안 쓰는
    write_report()가 쓴다. weld_numbers_by_sheet는 {시트 이름: [값, ...]} -
    write_spec_reports()가 시트 이름과 사양 이름이 같은 것만 그 사양에
    쓰는 데 쓴다.
    """
    try:
        wb = openpyxl.load_workbook(template_xlsx, data_only=True)
    except Exception as e:
        raise TemplateReadError(f'엑셀 파일을 열지 못했습니다: {e}') from e

    weld_numbers = []
    weld_sides = {}
    weld_numbers_by_sheet = {}
    seen = set()
    any_recognizable_sheet = False
    recognizable_sheets = []   # 양식은 맞는데 값이 하나도 없을 수 있는 시트 - 빈 템플릿 폴백용

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        cols = resolve_columns(ws)
        seq_col, lh_col, rh_col = cols['seq'], cols['lh'], cols['rh']
        if not (seq_col or lh_col or rh_col):
            continue   # 이 시트는 우리가 아는 양식이 아니다 - 건너뛴다
        any_recognizable_sheet = True
        recognizable_sheets.append(sheet_name)
        sheet_numbers = []
        sheet_seen = set()

        for r in range(_template_first_data_row(ws), ws.max_row + 1):
            candidates = []
            if seq_col:
                v = ws.cell(row=r, column=seq_col).value
                if v not in (None, ''):
                    candidates.append((v, None))
            if lh_col:
                v = ws.cell(row=r, column=lh_col).value
                if v not in (None, ''):
                    candidates.append((v, 'LH'))
            if rh_col:
                v = ws.cell(row=r, column=rh_col).value
                if v not in (None, ''):
                    candidates.append((v, 'RH'))

            for value, side in candidates:
                # 엑셀이 "1"을 숫자로 읽으면 1.0 float이 돼 "1.0"으로 어긋난다 - 정수면 정수로 되돌린다.
                if isinstance(value, float) and value.is_integer():
                    value = int(value)
                text = str(value).strip()
                if not text:
                    continue
                # 같은 용접점인데 표기가 다른 경우(시트마다 "0001"/"1"처럼 계열
                # 숫자 자릿수를 다르게 적어 온 걸 실제로 확인함)를 걸러내려면
                # 표기 그대로가 아니라 정규화한 값으로 중복을 판단해야 한다 -
                # 안 그러면 같은 용접점이 표기만 다르게 두 번 처리·기록된다
                # (실제로 겪음 - 71550-P9000_HP9S0181 결과에 5행/87행 전체가
                # 그대로 반복돼 있었음).
                norm = _output_weld_key(text)
                if side:
                    weld_sides[text] = side
                if norm not in sheet_seen:
                    sheet_seen.add(norm)
                    sheet_numbers.append(text)
                if norm not in seen:
                    seen.add(norm)
                    weld_numbers.append(text)

        if sheet_numbers:
            weld_numbers_by_sheet[sheet_name] = sheet_numbers

    if not any_recognizable_sheet:
        raise TemplateReadError(
            '"타점순서" 또는 "계열(LH/RH)" 열을 찾을 수 없습니다. 헤더가 원래 양식과 같은지 확인하세요.')
    if not weld_numbers:
        if all_weld_numbers:
            # 양식은 맞는데 어느 행에도 값이 없는 빈 템플릿 - 에러로 막지
            # 않고, 이 파일 양식은 그대로 두고 인식된 시트마다 도면 전체
            # 용접점을 채운다.
            all_weld_numbers = list(all_weld_numbers)
            weld_numbers_by_sheet = {name: list(all_weld_numbers) for name in recognizable_sheets}
            return all_weld_numbers, {}, weld_numbers_by_sheet
        raise TemplateReadError('처리할 용접번호가 채워진 칸이 없습니다. 타점순서 또는 계열 번호를 먼저 입력하세요.')

    return weld_numbers, weld_sides, weld_numbers_by_sheet


class OutputFileInUse(Exception):
    """결과 파일이 엑셀 등에서 열려 있어 쓸 수 없을 때."""


def _ensure_writable(path):
    """덮어쓰기 전에 파일이 잠겨 있는지 미리 확인한다.

    윈도우에서 결과 파일을 엑셀로 열어둔 채 실행하면 PermissionError가 나는데,
    파이썬 traceback만 보고는 원인을 알기 어려워서 먼저 걸러낸다.
    """
    if not os.path.exists(path):
        return
    try:
        with open(path, 'r+b'):
            pass
    except PermissionError:
        raise OutputFileInUse(path) from None


def _prepare_images(image_dir, image_cache_dir, output_xlsx):
    """image_dir가 없거나 존재하지 않으면 (None, None, None) - 이미지 기능 전체를 끈다.

    image_cache_dir 생략 시 결과 파일 옆에 `_image_cache` 폴더를 쓴다
    (크롭된 이미지를 매번 다시 만들지 않도록 캐시). background_ref는
    panel_capture.py가 같이 찍어둔 '빈 화면' 원본 - 있으면 배경을 정확히
    지우고, 없으면(수동 이미지 폴더) prepare_image가 흰배경 크롭으로 폴백한다.
    """
    if not image_dir or not os.path.exists(image_dir):
        return None, None, None
    if image_cache_dir is None:
        image_cache_dir = os.path.join(os.path.dirname(os.path.abspath(output_xlsx)), '_image_cache')
    background_ref = image_manager.find_background_reference(image_dir)
    return image_manager.build_image_index(image_dir), image_cache_dir, background_ref


# 조건표 비고에 쓰는 문구.
# 실무자가 조건표를 받아서 바로 행동할 수 있는 말로 적는다.
# (내부 판정 방법인 rel_surface / mirror / coord 같은 용어는 노출하지 않는다)
SPEC_INPUT_REQUIRED = '사양표 입력 필수'


def _panel_method_label(result):
    """판넬조합을 무엇으로 정했는지 실무 용어로. 여러 방법이 섞이면 함께 적는다.

    판정 정보가 없는 구 추출본은 빈칸으로 둔다 - 없는 정보로 단정하지 않는다.
    """
    # lookup_for_spec()에서 실제 사양표로 후보를 걸러낸 경우에만
    # "사양표-거리기반"이라고 표시한다. 일반 lookup()은 사양표를 읽어
    # 성립 가능 사양만 검증할 뿐 판넬 자체를 고르지 않으므로 그렇게 표시하면 안 된다.
    method = (getattr(result, 'panel_method', '') or '').strip().upper()
    if method == 'REL_SURFACE':
        return 'REL SURFACE'
    if method == 'SPEC_GEOMETRY':
        return '사양표-거리기반'

    point = getattr(result, 'weld_point', None)
    if point is None:
        return None
    kinds = []
    for p in getattr(point, 'panels', ()):
        k = (getattr(p, 'source', '') or '').strip().lower()
        if not k:
            continue
        label = _PANEL_METHOD_LABEL.get(k, PANEL_METHOD_NONE)
        if label not in kinds:
            kinds.append(label)
    return ' / '.join(kinds) if kinds else None


def _needs_spec_input(result):
    """판넬이 설계 원본(REL_SURFACE)으로 확정되지 않았으면 사양표 입력이 필요하다.

    반드시 result.weld_point.panels(PanelRow)를 봐야 한다.
    result.panels는 PartInfo이고 거기 있는 source는 이름이 같을 뿐
    뜻이 완전히 다르다('name'/'master'/'csv' = 부품정보를 어디서 얻었나).
    이걸 잘못 보면 항상 'rel_surface가 아님'이 되어 전 행에 문구가 붙는다.

    판정 방법 정보가 아예 없는 CSV(구 추출본)는 판단을 보류한다 -
    없는 정보로 잘못된 경고를 띄우면 오히려 신뢰를 잃는다.
    """
    point = getattr(result, 'weld_point', None)
    if point is None:
        return False
    kinds = [(getattr(p, 'source', '') or '').strip().lower()
             for p in getattr(point, 'panels', ())]
    kinds = [k for k in kinds if k]
    if not kinds:
        return False
    if all(k == 'rel_surface' for k in kinds):
        return False
    # 사양표를 넣어서 이 조합이 어느 사양에 성립하는지까지 확인됐다면,
    # 담당자가 더 채워 넣을 게 없다. 사양표를 넣었는데도 "사양표 입력 필수"가
    # 그대로 뜨면 무엇을 더 하라는 건지 알 수 없다(실제로 지적받음).
    if getattr(result, 'spec_matches', ()):
        return False
    return True


def _log_usage(result, cond, source):
    """이 결과(정확일치/유사조건/ML예측)를 팀 서버에 기록해 사용 이력이 쌓이게
    한다. server_client는 실패해도 예외를 던지지 않으니 여기서도 따로
    try/except 하지 않는다 - 서버 문제로 리포트 생성이 막히면 안 된다.

    지금 db.py/ml.py는 펄스 하나(전류/시간 한 쌍)만 기록한다 - 다중 임펄스
    조건이면 그중 하나만 남긴다(전체 이력이 아니라 근사 추세를 보는 용도라
    당장은 이 정도로 충분하다고 판단, 필요해지면 스키마를 확장하면 됨).

    2026-08-26 수정: pulses[0](1통전)은 재질과 무관하게 거의 항상 같은 값인
    예열/예비통전이고, 재질·두께 조합에 따라 실제로 달라지는 '진짜' 조건은
    pulses[1](2통전)이다(seed_nq5a.py에서 먼저 발견·수정한 것과 동일한 문제).
    여기서도 계속 pulses[0]을 심고 있어서, 실사용 중 GUI가 로깅하는
    '실측'/'예측' 데이터가 실시간으로 이 버그에 오염되고 있었다 - usage.db를
    직접 조회해 실제로 확인함(예: 서로 다른 7개 재질조합인데 전류=6.0/
    시간=50.0으로 동일하게 찍힌 레코드 68건 발견, NQ5a DASH의 1통전 고정값과
    정확히 일치). pulses[1]이 있으면 그걸 쓰고, 없거나(단일 펄스만 있는
    ML예측 등) 비어있으면 pulses[0]으로 안전하게 대체한다.
    """
    # 2026-08-27: 도경님 지시로 GUI 결과의 자동 서버 로깅을 전면 중단.
    # 사람 확인 전에 실측/예측 결과가 그대로 usage.db에 쌓여 재학습에도
    # 반영되던 문제(위 pulses[0] 오염 사고 등) 때문 - 자세한 경위는
    # claude 프로젝트 문서(판넬조건표_실사_진행상황.md) 2026-08-27 섹션 참고.
    # 다시 켜려면 아래 return 한 줄만 지우면 된다(그 외 로직은 그대로 둠).
    return
    if not result.panels or not cond.pulses:
        return
    pairs = [(p.material, p.thickness) for p in result.panels]
    if len(cond.pulses) > 1 and cond.pulses[1][0] is not None and cond.pulses[1][1] is not None:
        current, time_cy = cond.pulses[1]
    else:
        current, time_cy = cond.pulses[0]
    server_client.log_result(pairs, current=current, time_cy=time_cy, force=cond.force,
                             source=source, drawing=result.weld_no)


def _write_result_row(ws, r, cols, result, image_index=None, image_cache_dir=None,
                      background_ref=None, side=None, series_text=None):
    """LookupResult 한 건을 r행에 쓴다. write_report()/write_spec_reports() 공용.
    이미지가 한 칸이라도 삽입됐으면 True를 돌려준다(행 높이 조정용).

    side: 업로드 템플릿에서 실무자가 RH 칸에 직접 적어 왔다는 게 확인된
    경우에만 쓴다(그 칸 그대로 돌려줌). 그 외(타점순서 칸 자동 채움 등)엔
    계열(LH/RH) 칸을 건드리지 않는다 - 계열 칸에 용접번호(전체 이름이든
    뒷자리 숫자든)를 채워 넣었더니 실무자 입력칸에 우리가 지어낸 값이
    들어간 것처럼 보인다는 지적을 받았다. 대신 타점순서 칸에 용접번호
    맨 끝자리 숫자(weld_point_no - 구분자 개수와 무관하게 문자열 끝의
    숫자)만 채운다."""
    number = _canonical_output_weld_no(series_text if series_text is not None else result.weld_no)

    seq_col = cols.get('seq')
    if seq_col:
        _put(ws, r, seq_col, number)
        # 계열(LH/RH) 칸은 이제 여기서 안 채운다 - 이전 실행이나 업로드
        # 원본에 남아있던 값이 있으면(실제로 지적받음 - "계열에 용접 정보
        # 적혀있다") 깨끗이 비운다. side로 실무자가 실제로 적어 온 칸이
        # 확인되면(진짜 실무자 입력이므로) 그 칸만은 건드리지 않고 남긴다.
        keep_col = (cols.get('rh') if side == 'RH' else cols.get('lh')) if side else None
        for col in (cols.get('lh'), cols.get('rh')):
            if col and col != keep_col:
                _put(ws, r, col, None)
    else:
        # 타점순서 칸 자체가 없는 양식이면(구식 양식 등) 계열 칸에라도
        # 넣는다 - 안 그러면 결과가 표 어디에도 안 남는다. LH/RH 둘 다 열이
        # 있는 양식은 업로드 원본에 그 행의 반대쪽 계열 칸에 다른(무관한)
        # 번호가 이미 적혀 있을 수 있어(실제로 겪음 - REINF SIDE OTR 건:
        # 같은 행에 LH="0103", RH="0177") 이번에 쓰는 칸만 남기고 반대쪽은
        # 비운다.
        series_col = cols['rh'] if side == 'RH' and cols['rh'] else cols['lh']
        other_col = cols['lh'] if series_col == cols['rh'] else cols['rh']
        if other_col and other_col != series_col:
            _put(ws, r, other_col, None)
        _put(ws, r, series_col, number)

    thk_first, thk_last = _L(cols['thicknesses'][0]), _L(cols['thicknesses'][-1])
    pnl_first, pnl_last = _L(cols['panels'][0]), _L(cols['panels'][-1])

    inserted_image = False
    # 판넬 칸이 몇 개인지는 양식마다 다르다(보통 PNL①~④). 판넬이 칸보다
    # 많으면 예전엔 IndexError로 죽었다 - 못 적는 판넬은 건너뛰되, 어느
    # 판넬이 표에서 빠졌는지는 아래 "판넬 조합" 칸에 전부 남으므로 정보가
    # 사라지지는 않는다.
    slots = min(len(cols['panels']), len(cols['materials']), len(cols['thicknesses']))
    if len(result.panels) > slots:
        print(f'[경고] {result.weld_no}: 판넬 {len(result.panels)}장인데 양식엔 칸이 '
              f'{slots}개뿐이라 뒤쪽은 표에 못 적었습니다(판넬 조합 칸에는 전부 남습니다).',
              file=sys.stderr)
    for idx, panel in enumerate(result.panels[:slots]):
        col = cols['panels'][idx]
        placed = False
        if image_index is not None:
            img_path = image_manager.prepare_image(panel.part_no, image_index, image_cache_dir,
                                                    background_ref=background_ref)
            if img_path and image_manager.insert_panel_image(ws, f'{_L(col)}{r}', img_path):
                placed = True
                inserted_image = True
        if not placed:
            _put(ws, r, col, panel.part_no)   # 이미지 없으면 기존처럼 품번 텍스트
        _put(ws, r, cols['materials'][idx], panel.material)
        _put(ws, r, cols['thicknesses'][idx], panel.thickness)

    _put(ws, r, cols['subtotal'], f'=SUM({thk_first}{r}:{thk_last}{r})')
    # 겹수는 COUNTA(PNL①~④)로 세면 안 된다. PNL 칸에 판넬 이미지가 들어가면
    # 이미지는 셀 위에 떠 있는 개체라 셀 값이 비고, COUNTA가 0을 돌려준다
    # (실제로 겪음 - 이미지가 들어간 결과물은 겹수가 전부 0이었다).
    # 조회로 확정된 판넬 수를 그대로 쓴다.
    _put(ws, r, cols['panel_count'], len(result.panels))
    _put(ws, r, cols['combo'], ' / '.join(p.part_no for p in result.panels))
    # "용접점 정보" - 계열 칸엔 뒷자리만 들어가니, 도면 원본 용접번호
    # 전체를 그대로 확인할 수 있는 칸을 따로 둔다(비고에도 남지만, 비고는
    # 조건 문구까지 섞여 길어서 용접번호만 바로 보기 어렵다는 요청).
    _put(ws, r, cols.get('weld_info'), result.weld_no)

    cond_status = COND_UNKNOWN
    cond_ref = ''
    if result.status == PREDICTED_PULSE and result.condition is not None:
        # ── 다펄스 조합 (2026-09-03 추가) ──────────────────────────────
        # server/ml.py의 다펄스 분류기가 "이 조합은 83ms씩 끊어 쳐야 한다"고
        # 판단한 경우. 2통전 전류/시간은 단일통전 행으로만 학습된 값이라 이
        # 조합엔 그대로 못 쓴다 - lookup.py가 애초에 pulses=()로 비워서
        # 넘긴다. 여기서 숫자를 대신 채워 넣지 않는다(§7 구현 4번, 원래
        # 계획 그대로) - 틀린 종류의 값을 그럴듯하게 내놓는 게 아무 값도
        # 없는 것보다 위험하다는 게 이 프로젝트의 원칙이다.
        cond = result.condition
        _put(ws, r, cols['force'], cond.force)          # 가압력은 통전방식과 무관 - 그대로 사용
        _put(ws, r, cols['squeeze'], cond.squeeze)       # 스퀴즈는 디폴트값(예측 아님)
        # 1통전/2통전 칸은 의도적으로 비워 둔다(_put 호출 자체를 안 함).
        cond_status = COND_PREDICTED_PULSE
        note = (f'[다펄스] {cond.pulse_note} - 아래 전류/시간 칸은 일부러 비웠습니다'
                f'(단일통전 기준으로 학습된 값이라 이 조합엔 못 씀). '
                f'가압력/스퀴즈만 참고하고, 통전 조건은 담당자가 과거 유사 다펄스'
                f'사례를 참고해 직접 정하세요. {cond.source_file}')
        cond_ref = note
        # ⚠️ _log_usage는 지금 최상단 return으로 꺼져 있다(2026-08-27).
        # 다시 켜더라도 이 행은 부르지 않는 게 맞다 - pulses가
        # 비어 있어서 로깅할 전류/시간 자체가 없다.
    elif result.status == PREDICTED and result.condition is not None:
        # 정확일치도 유사조건도 없어서 팀 서버(축적된 실사용 데이터로 학습한
        # ML)가 추정한 값. 실측/규칙기반 매칭(COND_MATCH)과 절대 같은 취급을
        # 하면 안 되므로 cond_status를 별도로 눈에 띄게 남긴다.
        cond = result.condition
        # 2026-08-31 수정: ML예측은 펄스를 하나만 만드는데(lookup.py), 그걸
        # zip(cols['pulses'], ...)로 쓰면 zip이 짧은 쪽에서 멈춰 **1통전 칸**에
        # 찍혔다 - 템플릿의 첫 펄스 열쌍이 1통전이라서. 현장에서는 "예열을
        # 9.2kA로 하라"로 읽히는 값이었다(정확일치 행은 1통전이 6.0인데
        # ML예측 행만 9점대로 찍혀 있었음).
        #
        # 모델이 학습한 타깃은 2통전(본통전)이므로 2통전 칸에 넣는다.
        #
        # 1통전은 한동안 비워뒀다(아진 "1통전은 라인고정값 아닙니다"). 2026-09-01
        # 추가 답변에서 "1통전 시간은 보통 3CY을 사용함, 예열이라 3CY로도 충분"이
        # 나와, 지어내는 게 아니라 문서화된 표준값을 넣는 것이 되었으므로
        # lookup.DEFAULT_PULSE1_* 로 채운다. 예측이 아니라는 것은 비고에 밝힌다.
        pulse_cols = cols['pulses']
        if len(cond.pulses) >= 2:
            # 2026-09-01 이후: lookup이 (1통전 디폴트, 2통전 예측) 순서로 준다.
            # 순서대로 그대로 넣는다.
            for (cur_col, time_col), (current, cycles) in zip(pulse_cols, cond.pulses):
                _put(ws, r, cur_col, current)
                _put(ws, r, time_col, cycles)
        else:
            # 펄스가 1개뿐인 경우(구버전 서버 응답 등)는 반드시 **2통전 칸**에
            # 넣는다. zip으로 그냥 흘리면 첫 열쌍(=1통전)에 찍혀서 현장에서
            # "예열을 9.2kA로 하라"로 읽힌다 - 실제로 났던 버그다.
            main_slot = pulse_cols[1] if len(pulse_cols) > 1 else pulse_cols[0]
            for (current, cycles) in cond.pulses[:1]:
                _put(ws, r, main_slot[0], current)
                _put(ws, r, main_slot[1], cycles)
        _put(ws, r, cols['force'], cond.force)
        # 스퀴즈는 ML이 예측한 값이 아니라 디폴트 3CY다(lookup.DEFAULT_SQUEEZE_CY).
        # 재질·두께가 아니라 호기·좌우 용접건이 정하는 설비값이라 도면만으로는
        # 알 수 없다 - 비고에 예측이 아니라고 반드시 밝힌다.
        _put(ws, r, cols['squeeze'], cond.squeeze)
        cond_status = COND_PREDICTED
        # 이 행에서 ML이 실제로 예측한 건 2통전과 가압력뿐이다. 1통전과 스퀴즈는
        # 디폴트값이라 담당자가 "모델이 맞힌 값"으로 오해하면 안 된다.
        # ⚠️ 비고 칸('note')은 요구사항상 항상 공란이라(아래 _put(... None))
        #    거기 적으면 아무 데도 안 나간다 - 실제로 화면에 보이는
        #    '용접점 참조'(cond_ref) 칸에 붙인다.
        defaults = []
        if len(cond.pulses) >= 2:
            p1c, p1t = cond.pulses[0]
            defaults.append(f'1통전 {p1c}kA·{p1t}CY')
        if cond.squeeze is not None:
            defaults.append(f'스퀴즈 {cond.squeeze}CY')
        default_note = ''
        if defaults:
            # 2026-09-07: 참조 칸이 너무 길다는 피드백(도경님) - 스퀴즈 설비값
            # 설명까지 풀어 쓰던 걸 "디폴트값(예측 아님)" 한 마디로 줄였다.
            default_note = f" / {' · '.join(defaults)}는 디폴트값(예측 아님)"
        cond_ref = (cond.source_file or '') + default_note or None
        # note는 비고 칸엔 항상 안 나가지만(_put(... None) 참고), 아래
        # _needs_spec_input 분기가 note를 그대로 이어붙여 참조하므로 다른
        # 분기들처럼 값은 채워둔다(안 그러면 이 분기에서만 NameError).
        note = cond_ref or ''
        _log_usage(result, cond, source='예측')
    elif result.condition is not None:
        for (cur_col, time_col), (current, cycles) in zip(cols['pulses'],
                                                          result.condition.pulses):
            _put(ws, r, cur_col, current)
            _put(ws, r, time_col, cycles)
        _put(ws, r, cols['force'], result.condition.force)
        _put(ws, r, cols['squeeze'], result.condition.squeeze)
        cond = result.condition
        # 같은 판넬조합에 조건이 여러 개였으면 항목별 중앙값으로 메운 값이라,
        # 어느 승인조건 하나를 그대로 쓴 게 아니다 - 반드시 담당자가 봐야 한다.
        if cond.needs_review:
            cond_status = COND_REVIEW
            files = cond.variant_source_files
            cond_ref = ', '.join(files) if files else (cond.source_file or None)
            note = (f'[{cond.origin}] 같은 판넬조합에 조건 {len(cond.variants)}건 - '
                    f'항목별 중앙값 사용(참조 용접번호 {", ".join(cond.variant_sources)}) - 담당자 확인 필요')
        else:
            cond_status = COND_MATCH
            cond_ref = cond.source_file or None
            note = f'[{cond.origin}] 규칙기반 매칭(참조 용접번호 {cond.source_weld_no})'
            note += ' - 담당자 확인 필요' if cond.is_approved else ' - 승인조건 아님, 그대로 사용 금지'
        if any(p.source == 'master' for p in result.panels):
            note += ' / 일부 재질은 품번 마스터에서 조회'
        if cond.is_approved:
            # 실제 승인조건으로 확정된 값만 서버에 기록한다 - [가상]/[출처미상]
            # 데이터까지 "실측 이력"인 것처럼 쌓이면 나중에 ML이 그걸 진짜인
            # 줄 알고 배운다.
            _log_usage(result, cond, source='실측')
    elif result.status == SIMILAR and result.candidates:
        # 정확일치가 없어 가장 가까운 후보를 참고로 채워둔다 - 확정값이 아니다.
        dist, conf, key, cond = result.candidates[0]
        for (cur_col, time_col), (current, cycles) in zip(cols['pulses'], cond.pulses):
            _put(ws, r, cur_col, current)
            _put(ws, r, time_col, cycles)
        _put(ws, r, cols['force'], cond.force)
        _put(ws, r, cols['squeeze'], cond.squeeze)
        note = (f'[유사조건 추천, 신뢰도 {conf:.0%}] {describe_key(key)} '
                f'(참조 용접번호 {cond.source_weld_no}) - 정확일치 아님, 반드시 담당자 확인 후 사용')
        cond_status = COND_REVIEW
        cond_ref = cond.source_file or None
        # 유사조건은 이 판넬조합을 실제로 측정한 값이 아니라 다른(비슷한)
        # 조합의 값을 빌려온 것이다 - '실측'으로 기록하면 이 조합을 측정한
        # 적이 있는 것처럼 남아 나중에 ML 학습을 오염시킨다. ML예측과 같은
        # 취급('예측') - 사람 검토 전까지는 재학습에 안 쓰인다.
        _log_usage(result, cond, source='예측')
    elif result.status == NO_CONDITION_LOW_CONF:
        # 2026-09-04 추가. ML이 예측을 시도하긴 했으나 신뢰도가 '낮음'이라
        # (재질조합 자체가 없거나, 재질조합은 있어도 이 두께조합이 처음)
        # lookup.py가 값을 아예 안 준 경우 - COND_UNKNOWN처럼
        # 값 칸은 비워 두되, "정말 아무 근거도 없음"과 구분해서 왜 비었는지
        # 밝힌다 - 데이터를 더 모으면 다음번엔 예측이 나올 수 있다는 뜻이라
        # 담당자에게 실질적으로 다른 정보다.
        note = ('ML예측을 시도했으나 이 재질/두께조합의 학습 데이터가 부족해 '
               '신뢰도가 낮아 값을 표시하지 않았습니다 - 데이터가 쌓이면 재학습 후 다시 시도하세요')
        cond_status = COND_PREDICTED_LOW_CONF
        cond_ref = note
    else:
        # 조건을 못 찾았다. 전류·시간·가압력 칸은 건드리지 않는다 - 값이
        # 있으면 실무자가 그대로 쓸 위험이 있어서, 아예 비워 둔다(요청받음).
        note = result.status
        cond_status = COND_UNKNOWN
    _put(ws, r, cols.get('cond_status'), cond_status)
    _put(ws, r, cols.get('cond_ref'), cond_ref or None)
    _put(ws, r, cols.get('panel_method'), _panel_method_label(result))
    # 성립 사양은 비고에 문장으로 붙이지 않는다 - 조건 문구와 섞여 길어지고,
    # 실무자가 "이 사양 정보가 왜 여기 있지"로 읽는다(실제로 지적받음).
    # 판정에 쓰인 정보이므로 '판넬조합 분류 방식' 칸에서 확인하면 된다.
    # 판넬이 REL_SURFACE(설계 원본)로 확정되지 않은 경우 = 거리/좌표/폴더 추정.
    # 어느 부품인지 코드가 단정할 수 없으므로 담당자가 사양표를 보고 확정해야 한다.
    # 문구에 판정 방법(rel_surface/mirror/coord 같은 내부 용어)은 쓰지 않는다 -
    # 조건표를 받는 실무자는 그게 뭔지 모르고, 알아야 할 것은 "내가 뭘 해야 하는가"다.
    if _needs_spec_input(result):
        note = f'{SPEC_INPUT_REQUIRED} / {note}'

    # 비고는 사용자 요구사항에 따라 항상 공란으로 둔다.
    # 용접점 전체 이름은 '용접점 정보', 조건 출처 파일명은 '용접점 참조'에서 확인한다.
    _put(ws, r, cols['note'], None)

    return inserted_image


def write_report(output_xlsx, weld_numbers=None, weld_sides=None, weld_numbers_by_sheet=None,
                 lookup=None, template_path=TEMPLATE_PATH, image_dir=None, image_cache_dir=None,
                 progress=None):
    """용접번호들을 조회해 엑셀에 기록. (성공, 조건없음, 재질확인필요,
    번호없음, 유사추천) 건수 반환.

    image_dir를 주면 PNL 칸에 품번 텍스트 대신 그 부품 이미지를 넣는다
    (없는 품번은 기존처럼 텍스트). 안 주면 기존과 완전히 동일하게 동작한다.

    weld_sides: {용접번호: 'LH'|'RH'} - read_weld_numbers_from_template()가
    계열 칸에서 값을 읽어온 경우 그 칸 그대로 결과를 놓는다. None이거나
    해당 용접번호가 없으면 기존처럼 LH 칸에 쓴다.

    weld_numbers_by_sheet: {시트 이름: [용접번호, ...]} -
    read_weld_numbers_from_template()의 반환값을 그대로 넘기면 된다. 지정하면
    실무자가 올린 그 "용접조건표" 파일(template_path) 자체를 그대로 복사해서,
    그 안에 이미 있는 시트에 결과만 채운다 - 우리 내부 기본 템플릿을 새로
    쓰지 않는다(양식·서식·기존 데이터를 그대로 보존하기 위함, 실제로
    요청받음). 시트가 몇 개든 업로드된 파일에 있는 시트 이름 그대로 채운다.
    None이면(CATPart 전체를 훑는 등 업로드 파일이 없는 경우) 기존처럼
    내부 기본 템플릿의 "용접조건표" 시트 하나에 flat하게 쓴다.

    progress(stage, done, total, detail): 한 행 쓸 때마다 호출한다(용접점
    많으면 리포트 생성이 몇 분씩 걸리는데, 그동안 화면에 진행률(%)이 하나도
    안 움직이던 문제 - 이제 실시간으로 done/total을 보내준다).

    반환: weld_numbers_by_sheet를 줬으면 {시트 이름: {'counts': {...},
    'excluded': 0}} (write_spec_reports()와 같은 모양 - GUI가 이미 이 모양을
    구분해서 표시함), 아니면 counts 하나(기존과 동일, 하위 호환).
    """
    progress = progress or (lambda *a, **k: None)
    weld_sides = weld_sides or {}
    lookup = lookup or WeldConditionLookup()

    _warn_conflicts(lookup)

    _ensure_writable(output_xlsx)

    if weld_numbers_by_sheet:
        return _write_report_in_place(output_xlsx, lookup, weld_numbers_by_sheet, weld_sides,
                                      template_path, image_dir, image_cache_dir, progress)

    if weld_numbers is None:
        weld_numbers = lookup.all_weld_numbers()
    weld_numbers = _dedupe_weld_numbers_for_output(weld_numbers)

    _copy_template(template_path, output_xlsx)
    wb = openpyxl.load_workbook(output_xlsx)
    ws = wb['용접조건표']
    cols = resolve_columns(ws)      # 열 위치는 헤더 이름으로 찾는다
    _ensure_extra_columns(ws, cols)  # 비고/용접점 정보/판넬조합/겹수 중 없는 칸만 채워 넣는다
    _clear_data_rows(ws)

    image_index, image_cache_dir, background_ref = _prepare_images(image_dir, image_cache_dir, output_xlsx)

    counts = {OK: 0, NO_CONDITION: 0, MATERIAL_UNKNOWN: 0, NO_WELD_POINT: 0, SIMILAR: 0}
    any_image = False
    r = FIRST_DATA_ROW
    total = len(weld_numbers)
    unmatched = []

    for idx, weld_no in enumerate(weld_numbers, 1):
        result = lookup.lookup(weld_no)
        if result.status in UNMATCHED_STATUSES:
            counts[result.status] = counts.get(result.status, 0) + 1
            unmatched.append((weld_no, None, result.status))
            progress('report', idx, total, f'{weld_no} 매칭 안됨')
            continue
        if _geometry_needs_spec(lookup, result):
            progress('report', idx, total, f'{weld_no} 사양표 없음(거리기반) - 제외')
            continue
        if _panel_count_mismatch(weld_no, result.panel_count):
            unmatched.append((weld_no, None, PANEL_COUNT_MISMATCH, *_mismatch_detail(result, weld_no)))
            progress('report', idx, total, f'{weld_no} 겹수 불일치로 제외')
            continue
        counts[result.status] = counts.get(result.status, 0) + 1
        if _write_result_row(ws, r, cols, result, image_index, image_cache_dir, background_ref,
                             side=weld_sides.get(weld_no), series_text=weld_no):
            any_image = True
        r += 1
        progress('report', idx, total, f'{weld_no} 기록')

    _apply_row_format(ws, r - 1, min_height=55 if any_image else None)
    _write_unmatched_sheet(wb, unmatched)
    wb.save(output_xlsx)
    export_result_sheets_to_csv(wb, output_xlsx)
    return counts


def _clear_managed_cells(ws, cols, first_row):
    """결과를 다시 쓰기 전에, 우리가 채우는 칸들을 전체 데이터 구간에서 미리 비운다.

    _write_report_in_place는 매칭된 결과만 위에서부터 순서대로 채운다(예:
    98개 중 66개만 매칭되면 5~70행만 쓴다). 업로드된 파일이 이전에 이미
    한 번 채워졌던 파일이면(또는 계열 칸 원본 값이 남아있으면), 우리가
    안 건드리는 71행 이후에 "계열 번호는 있는데 판넬/재질/조건은 빈칸"인
    행이 그대로 남아 실제로 매칭됐는지 안 됐는지 알 수 없게 된다(실제로
    지적받음 - "계열에 해당하는 용접점이 있는데 안 적히는 것도 있다").
    그래서 우리가 쓰는 칸만(서식/다른 칸은 안 건드림) 전체 구간에서
    먼저 비우고, 그 다음 실제로 매칭된 결과만 위에서부터 다시 채운다 -
    이러면 결과가 없는 행은 계열 번호도 같이 비어 있어 "매칭 안 시도됨"과
    "매칭 안 됨(매칭 안됨 시트에 있음)"이 섞여 보이지 않는다.
    """
    managed_cols = [cols['lh'], cols['rh'], cols['subtotal'], cols['panel_count'],
                    cols['combo'], cols['force'], cols['squeeze'], cols['note'],
                    cols.get('weld_info'), cols.get('cond_status'), cols.get('cond_ref'),
                    cols.get('panel_method')]
    managed_cols += cols['panels'] + cols['materials'] + cols['thicknesses']
    for cur_col, time_col in cols['pulses']:
        managed_cols += [cur_col, time_col]
    managed_cols = [c for c in managed_cols if c]
    for r in range(first_row, ws.max_row + 1):
        for c in managed_cols:
            ws.cell(row=r, column=c).value = None


def _normalize_spec_name(value):
    """시트명/사양명을 비교하기 위한 정규화(공백·줄바꿈·대소문자 무시)."""
    if value is None:
        return ''
    return ''.join(str(value).split()).upper()


def _resolve_sheet_spec_name(sheet_name, spec_names):
    """업로드 조건표 시트명이 사양명과 같은지 조금 더 유연하게 찾는다.

    정확히 같거나, 공백/줄바꿈만 다른 경우를 우선 허용한다.
    예: '99000 AJIN000' 시트도 사양표의 '99000AJIN000'으로 인식한다.
    애매하게 여러 사양과 맞으면 임의 선택하지 않고 None을 반환한다.
    """
    target = _normalize_spec_name(sheet_name)
    matches = [name for name in spec_names if _normalize_spec_name(name) == target]
    return matches[0] if len(matches) == 1 else None


def _write_report_in_place(output_xlsx, lookup, weld_numbers_by_sheet, weld_sides,
                           template_path, image_dir, image_cache_dir, progress):
    """실무자가 올린 "용접조건표"(계열만 채운 파일) 자체를 그대로 복사해서,
    그 안에 이미 있는 시트에 결과만 채운다.

    예전엔 우리 내부 기본 템플릿을 새로 복사해서 썼는데(공정 'S100' 고정값,
    상태별 색칠 등 우리 쪽 부가 요소가 섞여 있었음), 실무자가 올린 파일이
    이미 정답 양식이니 그걸 그대로 복사해서 쓰는 게 맞다는 요청을 받았다 -
    서식/기존 데이터는 손대지 않고, 우리가 채워야 할 칸(재질/두께/이미지/
    용접조건/계열/비고)만 값을 써넣는다. 시트가 몇 개든 상관없이 업로드된
    파일에 실제로 있는 시트만 채운다(없는 시트를 새로 만들지 않음).

    시트 이름이 사양표(spec_xlsx)의 실제 사양 이름과 겹치면(예: 시트
    "99000AJIN000" == 사양표의 "99000AJIN000" 열) 그 시트는 일반 조회
    대신 lookup_for_spec()으로 그 사양에서 실제로 성립하는 판넬조합만
    골라 쓴다 - 사양표를 줬는데도 모든 시트에 똑같은 조합이 그대로
    복사돼 사양표가 전혀 반영 안 되는 것처럼 보이던 문제(실제로 지적받음
    - "사양표 있어도 99200만 고려하고 나머지는 안 하는 것 같다")를 고친
    것. 사양 이름과 안 겹치는 시트(계열만 있는 일반 템플릿)는 기존처럼
    일반 조회 그대로 쓴다.
    """
    _copy_template(template_path, output_xlsx)
    wb = openpyxl.load_workbook(output_xlsx)

    image_index, image_cache_dir, background_ref = _prepare_images(image_dir, image_cache_dir, output_xlsx)

    weld_numbers_by_sheet = {
        name: _dedupe_weld_numbers_for_output(nums)
        for name, nums in weld_numbers_by_sheet.items()
    }
    total = sum(len(nums) for nums in weld_numbers_by_sheet.values())
    done = 0

    # 사양표를 줬고 시트 이름이 사양 이름과 같으면, 그 시트는 그 사양의
    # 표로 본다. 예전엔 시트 이름과 무관하게 사양 구분 없는 조회만 해서,
    # 사양별 시트 3장에 똑같은 판넬 조합이 그대로 복사됐다(실제로 지적받음 -
    # "사양표를 아예 고려 안 한다"). 사양별 시트 분리 체크박스와 무관하게
    # 여기서 바로 사양을 반영한다.
    spec_names = set(spec_filter.spec_list(lookup.specs)) if lookup.specs else set()

    summary = {}
    unmatched = []
    spec_filter_logs = []
    for sheet_name, numbers in weld_numbers_by_sheet.items():
        if sheet_name not in wb.sheetnames:
            continue   # 이론상 안 생겨야 하지만 방어적으로 건너뛴다
        spec_name = _resolve_sheet_spec_name(sheet_name, spec_names)
        use_spec = spec_name is not None
        ws = wb[sheet_name]
        cols = resolve_columns(ws)
        r = _template_first_data_row(ws)
        format_ref_row = r   # 서식 기준 - 업로드 파일의 첫 데이터 행
        _ensure_extra_columns(ws, cols)
        _clear_managed_cells(ws, cols, r)

        # 위에서 실제 사양명으로 정규화 매칭한 값을 그대로 사용한다.
        counts = {OK: 0, NO_CONDITION: 0, MATERIAL_UNKNOWN: 0, NO_WELD_POINT: 0, SIMILAR: 0}
        excluded = 0
        any_image = False

        for weld_no in numbers:
            done += 1
            if spec_name:
                # 성공/제외 여부와 무관하게 사양 필터 전후를 모두 남긴다.
                # 특히 NO_SPEC_MATCH로 조용히 빠지는 판넬도 여기서 확인 가능하다.
                spec_filter_logs.append(_spec_filter_log_record(lookup, weld_no, spec_name))
                result, method = lookup.lookup_for_spec(weld_no, spec_name)
                if result is None:
                    if method in UNMATCHED_STATUSES:
                        unmatched.append((weld_no, sheet_name, method))
                        progress('report', done, total, f'[{sheet_name}] {weld_no} 매칭 안됨')
                    else:
                        # REL_SURFACE_NOT_APPLICABLE/NO_SPEC_MATCH - 이 사양엔
                        # 해당 없는 조합(다른 사양 전용) - 매칭 실패가 아니라
                        # 애초에 이 시트 대상이 아니므로 "매칭 안됨" 시트가
                        # 아니라 조용히 건너뛴다(write_spec_reports와 동일).
                        excluded += 1
                        progress('report', done, total, f'[{sheet_name}] {weld_no} 이 사양 아님')
                    continue
            else:
                result = lookup.lookup(weld_no)
                if result.status in UNMATCHED_STATUSES:
                    unmatched.append((weld_no, sheet_name, result.status))
                    progress('report', done, total, f'[{sheet_name}] {weld_no} 매칭 안됨')
                    continue
            if _geometry_needs_spec(lookup, result):
                progress('report', done, total, f'[{sheet_name}] {weld_no} 사양표 없음(거리기반) - 제외')
                continue
            if _panel_count_mismatch(weld_no, result.panel_count):
                unmatched.append((weld_no, sheet_name, PANEL_COUNT_MISMATCH, *_mismatch_detail(result, weld_no)))
                progress('report', done, total, f'[{sheet_name}] {weld_no} 겹수 불일치로 제외')
                continue
            counts[result.status] = counts.get(result.status, 0) + 1
            progress('report', done, total, f'[{sheet_name}] {weld_no} 기록')
            if _write_result_row(ws, r, cols, result, image_index, image_cache_dir, background_ref,
                                 side=weld_sides.get(weld_no), series_text=weld_no):
                any_image = True
                # 이미지가 들어간 행은 최소 높이를 확보한다 - 그 외엔
                # 업로드된 파일의 기존 행 높이/서식을 그대로 둔다.
                current = ws.row_dimensions[r].height
                ws.row_dimensions[r].height = max(current or 0, 55)
            # 서식(테두리·정렬·글꼴 등)을 첫 데이터 행 기준으로 맞춘다.
            # 결과를 순서대로 앞에서부터 채우다 보니, 업로드 파일 자체가
            # 뒤쪽 여분 행에는(예시로만 서식을 넣어둔 앞쪽 행과 달리)
            # 테두리·정렬이 기본값 그대로인 경우가 있어 뒤로 갈수록 표
            # 모양이 안 맞아 보였다(실제로 지적받음 - 정렬 이어서 테두리도
            # 빠짐). 배경색(fill)도 같이 맞춘다 - 열마다 정해진 색(PNL
            # 노란색 등)이라 행 기준으로 복사해도 같은 열끼리는 색이 그대로
            # 유지된다.
            if r != format_ref_row:
                for c in range(1, ws.max_column + 1):
                    src = ws.cell(row=format_ref_row, column=c)
                    dst = ws.cell(row=r, column=c)
                    dst.font = copy(src.font)
                    dst.fill = copy(src.fill)
                    dst.border = copy(src.border)
                    dst.alignment = copy(src.alignment)
                    dst.number_format = src.number_format
            r += 1

        summary[sheet_name] = {'counts': counts, 'excluded': excluded}

    _write_unmatched_sheet(wb, unmatched)
    _write_spec_filter_log_sheet(wb, spec_filter_logs)
    wb.save(output_xlsx)
    export_result_sheets_to_csv(wb, output_xlsx)
    return summary


def _pick_template_sheet(wb):
    """사양별 시트를 찍어낼 바탕 시트를 고른다.

    예전엔 이름이 정확히 "용접조건표"인 시트만 인정했다. 그런데 실무자가
    올리는 파일은 시트 이름이 사양 이름(99000AJIN000 등)인 경우가 많아서,
    멀쩡한 양식인데도 TemplateReadError로 죽었다(실제로 겪음).

    이름 대신 내용으로 고른다 - 헤더에서 우리가 채울 칸(재질/판두께)을
    찾을 수 있는 첫 시트면 바탕으로 쓸 수 있다. 이름이 맞는 시트가 있으면
    그것을 우선한다(기존 동작 유지).
    """
    if '용접조건표' in wb.sheetnames:
        return wb['용접조건표']
    for ws in wb.worksheets:
        try:
            cols = resolve_columns(ws)
        except Exception:
            continue
        if cols.get('materials') and cols.get('thicknesses'):
            return ws
    raise TemplateReadError(
        '템플릿에서 용접조건표 양식을 찾지 못했습니다 '
        f'(시트: {", ".join(wb.sheetnames)}). '
        '재질/판두께 헤더가 있는 시트가 하나는 있어야 합니다.')


def write_spec_reports(output_xlsx, lookup, weld_numbers=None, weld_sides=None,
                       weld_numbers_by_spec=None,
                       template_path=TEMPLATE_PATH,
                       image_dir=None, image_cache_dir=None, progress=None):
    """사양(ASSY)마다 시트를 따로 만들어 한 워크북에 담는다.

    REL_SURFACE로 확정된 조합은 그대로 정답으로 쓰고(사양표는 "이 시트에
    들어가도 되는지"만 판정), 거리/좌표 기반 조합은 사양표 수량으로 후보를
    걸러낸다 - 같은 자리에 사양별로 중복 배치된 판넬을 이렇게 갈라낸다
    (다른 팀원의 rel-surface-v2 브랜치에서 이식). `lookup`은 spec_xlsx를
    지정한 WeldConditionLookup이어야 한다.

    weld_numbers_by_spec: {사양이름: [용접번호, ...]} -
    read_weld_numbers_from_template()의 weld_numbers_by_sheet를 그대로
    넘기면 된다. 입력 템플릿이 사양별로 시트가 나뉘어 있었을 때(시트
    이름 == 사양 이름), 그 시트에서 온 번호만 해당 사양 시트에 쓴다 -
    시트 구분 없이 전부 합쳐서 모든 사양에 다 시도하면, 원래 한 사양에만
    있어야 할 용접점이 다른 사양 시트에도 나온다(실제로 지적받음). None이면
    (또는 그 사양 이름의 시트가 템플릿에 없었으면) 기존처럼 weld_numbers
    전체를 그 사양에 시도한다.

    progress(stage, done, total, detail): 사양 시트 전체를 통틀어(실제로
    시도할 조합 수 기준) 한 행 쓸 때마다 호출한다 - write_report()와 동일한
    이유.

    반환: {사양이름: {'counts': {...}, 'excluded': N}} - 시트별 요약.
    """
    progress = progress or (lambda *a, **k: None)
    weld_sides = weld_sides or {}
    if lookup.specs is None:
        raise ValueError('spec_xlsx를 지정한 WeldConditionLookup이 필요합니다.')
    if weld_numbers is None:
        weld_numbers = lookup.all_weld_numbers()

    _ensure_writable(output_xlsx)
    wb = openpyxl.load_workbook(template_path)
    template_ws = _pick_template_sheet(wb)
    _template_original_title = template_ws.title
    # 바탕 시트 이름이 사양 이름과 같으면(실무자 파일은 대개 그렇다) 아래
    # 루프의 del wb[사양이름] 이 바탕 시트 자체를 지워버려서, 다음 사양을
    # 찍어낼 때 "is not in list"로 죽는다. 이름을 비켜두면 그 일이 없다.
    # (사본을 뜨지 않고 이름만 바꾼다 - 사본을 만들면 원본 시트가 결과물에
    #  그대로 남는다. 이 시트는 마지막 wb.remove(template_ws)로 사라진다 -
    #  단, 아래에서 실제로 만든 시트가 하나도 없으면 지우지 않는다.)
    template_ws.title = '__템플릿바탕__'

    image_index, image_cache_dir, background_ref = _prepare_images(image_dir, image_cache_dir, output_xlsx)

    spec_names = spec_filter.spec_list(lookup.specs)
    # 입력 템플릿 시트 이름이 실제 사양 이름과 하나라도 겹쳐야 "사양별로
    # 나뉜 템플릿"으로 본다 - 그래야 시트 이름이 사양과 무관한 일반 템플릿
    # (예: "타점순서"만 채운 단일 시트)은 기존처럼 전체 목록을 모든 사양에
    # 시도하는 동작이 그대로 유지된다. 진짜 사양별 템플릿인데 특정 사양
    # 시트가 없으면(실무자가 그 사양은 안 채움) 그 사양엔 빈 목록을 준다 -
    # 안 그러면 한 사양에만 있어야 할 용접점이 다른 사양에도 새어 나간다.
    is_spec_organized = bool(weld_numbers_by_spec) and any(
        s in weld_numbers_by_spec for s in spec_names)

    def _numbers_for_spec(spec_name):
        if is_spec_organized:
            numbers = weld_numbers_by_spec.get(spec_name, [])
        else:
            numbers = weld_numbers
        return _dedupe_weld_numbers_for_output(numbers)

    total = sum(len(_numbers_for_spec(s)) for s in spec_names)
    done = 0

    summary = {}
    unmatched = []
    spec_filter_logs = []
    seen_unmatched = set()   # 같은 계열 번호가 여러 사양에서 다 "못 찾음"으로 나와도 한 번만 기록
    for spec_name in spec_names:
        sheet_title = spec_name[:31]   # 엑셀 시트명 31자 제한
        if sheet_title in wb.sheetnames:
            del wb[sheet_title]
        ws = wb.copy_worksheet(template_ws)
        ws.title = sheet_title
        cols = resolve_columns(ws)
        _ensure_extra_columns(ws, cols)  # 비고/용접점 정보/판넬조합/겹수 중 없는 칸만 채워 넣는다
        # 표가 아래로 밀린 양식이면 5행은 아직 헤더다. 실제 시작 행을
        # 찾아서 지우고 쓴다 - 안 그러면 헤더를 덮어써서 표가 깨진다.
        first_row = _template_first_data_row(ws)
        _clear_data_rows(ws, first=first_row)

        counts = {OK: 0, NO_CONDITION: 0, MATERIAL_UNKNOWN: 0, SIMILAR: 0}
        excluded = 0
        any_image = False
        r = first_row

        for weld_no in _numbers_for_spec(spec_name):
            done += 1
            spec_filter_logs.append(_spec_filter_log_record(lookup, weld_no, spec_name))
            result, method = lookup.lookup_for_spec(weld_no, spec_name)
            if result is None:
                # method가 NO_WELD_POINT/AMBIGUOUS_SERIES면 그 사양이 이
                # 용접점을 걸러낸 게 아니라 애초에 도면에서 못 찾은 것 -
                # "제외"가 아니라 "매칭 안됨"으로 따로 모은다.
                if method in UNMATCHED_STATUSES:
                    if weld_no not in seen_unmatched:
                        seen_unmatched.add(weld_no)
                        unmatched.append((weld_no, spec_name, method))
                else:
                    excluded += 1
                progress('report', done, total, f'[{sheet_title}] {weld_no} 제외/매칭안됨')
                continue
            if _geometry_needs_spec(lookup, result):
                progress('report', done, total, f'[{sheet_title}] {weld_no} 사양표 없음(거리기반) - 제외')
                continue
            if _panel_count_mismatch(weld_no, result.panel_count):
                if weld_no not in seen_unmatched:
                    seen_unmatched.add(weld_no)
                    unmatched.append((weld_no, spec_name, PANEL_COUNT_MISMATCH, *_mismatch_detail(result, weld_no)))
                progress('report', done, total, f'[{sheet_title}] {weld_no} 겹수 불일치로 제외')
                continue
            counts[result.status] = counts.get(result.status, 0) + 1
            progress('report', done, total, f'[{sheet_title}] {weld_no} 기록')
            if _write_result_row(ws, r, cols, result, image_index, image_cache_dir, background_ref,
                                 side=weld_sides.get(weld_no), series_text=weld_no):
                any_image = True
            r += 1

        _apply_row_format(ws, r - 1, min_height=55 if any_image else None)
        summary[spec_name] = {'counts': counts, 'excluded': excluded}

    _write_unmatched_sheet(wb, unmatched)
    _write_spec_filter_log_sheet(wb, spec_filter_logs)
    # 사양이 하나도 안 만들어지고(spec_names가 비어있었거나 전부 제외됨)
    # "매칭 안됨"/사양필터 로그 시트도 없으면, 바탕 시트를 지우는 순간
    # 워크북에 시트가 0개가 되어 openpyxl이 저장을 거부한다("At least one
    # sheet must be visible" - 실제로 겪음). 그럴 땐 바탕 시트를 지우지 않고
    # 원래 이름으로 되돌려 최소 빈 결과라도 남긴다 - 조건표 생성 자체가
    # 실패해서 아무 산출물도 못 받는 것보다 낫다.
    if len(wb.sheetnames) > 1:
        wb.remove(template_ws)
    else:
        template_ws.title = _template_original_title
    wb.save(output_xlsx)
    export_result_sheets_to_csv(wb, output_xlsx)
    return summary


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='용접번호 목록을 조회해 엑셀 용접조건표를 만든다.')
    parser.add_argument('output', help='만들 엑셀 파일 경로')
    parser.add_argument('weld_numbers', nargs='*',
                        help='조회할 용접번호들. 생략하면 용접점 DB 전체를 처리한다')
    add_source_options(parser)
    parser.add_argument('--images', default=None, metavar='폴더',
                        help='품번별 이미지 폴더 (선택). 있으면 PNL 칸에 품번 텍스트 대신 이미지를 넣는다.')
    parser.add_argument('--spec-sheets', action='store_true',
                        help='사양(ASSY)마다 시트를 따로 만든다. --spec 지정 필수.')
    args = parser.parse_args()
    check_inputs(args)

    output = args.output
    lookup = WeldConditionLookup(args.points, args.master, args.conditions,
                                 spec_xlsx=args.spec, similar_threshold=args.similar)
    try:
        if args.spec_sheets:
            if not args.spec:
                print('--spec-sheets는 --spec 지정이 필요합니다.', file=sys.stderr)
                sys.exit(1)
            summary = write_spec_reports(output, lookup, args.weld_numbers or None,
                                         image_dir=args.images)
            for spec_name, info in summary.items():
                c = info['counts']
                print(f'[{spec_name}] 매칭 {c.get(OK, 0)} / 유사추천 {c.get(SIMILAR, 0)} / '
                      f'ML예측 {c.get(PREDICTED, 0)} / ML예측(다펄스) {c.get(PREDICTED_PULSE, 0)} / '
                      f'ML예측 신뢰도낮음(미표시) {c.get(NO_CONDITION_LOW_CONF, 0)} / '
                      f'조건없음 {c.get(NO_CONDITION, 0)} / 재질확인필요 {c.get(MATERIAL_UNKNOWN, 0)} / '
                      f'제외 {info["excluded"]}')
            print(f'-> {output}')
        else:
            counts = write_report(output, args.weld_numbers or None, lookup=lookup,
                                  image_dir=args.images)
            print(f'매칭 {counts[OK]}건 / 유사추천 {counts[SIMILAR]}건 / '
                  f'ML예측 {counts.get(PREDICTED, 0)}건 / '
                  f'ML예측(다펄스) {counts.get(PREDICTED_PULSE, 0)}건 / '
                  f'ML예측 신뢰도낮음(미표시) {counts.get(NO_CONDITION_LOW_CONF, 0)}건 / '
                  f'조건없음 {counts[NO_CONDITION]}건 / '
                  f'재질확인필요 {counts[MATERIAL_UNKNOWN]}건 / 번호없음 {counts[NO_WELD_POINT]}건 -> {output}')
    except OutputFileInUse as e:
        print(f'결과 파일이 열려 있어서 저장할 수 없습니다: {e}', file=sys.stderr)
        print('엑셀에서 해당 파일을 닫고 다시 실행하세요.', file=sys.stderr)
        sys.exit(1)