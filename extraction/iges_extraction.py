# -*- coding: utf-8 -*-
"""IGES 파일 하나를 처음부터 끝까지 처리해, GUI가 그대로 쓸 수 있는 결과
객체로 돌려준다.

gui/worker.py는 추출 결과 객체(ok/error/stats/base/final_csv/
captured_image_dir 등)를 보고 그 뒤 용접조건표 생성(lookup/write_report/
write_spec_reports)까지 이어간다. 추출 엔진이 어느 파일 포맷을 파싱하든
이 모양만 지키면 그 뒤 조건 매칭/리포트 코드는 손댈 필요가 없다 - 실제
파싱은 IgesParser가 한다.

IGES에도 REL_SURFACE/트리순회/좌표추출 같은 CATIA 개념이 없어 그 항목들은
0/빈 값으로 정직하게 남긴다(지어내지 않는다).
"""
import csv
import os
import threading
import time

from iges_parser import IgesParser
from iges_structure import save_structure_metadata
from offscreen_render import OffscreenRenderer
from iges_preview import export_shapes_preview_stl


class IgesExtractionStats:
    """GUI(app.py의 _serialize_result)가 s.welds/s.hits를 그대로
    읽으므로 그 필드만 최소로 맞춘다."""

    def __init__(self):
        self.nodes = 0                # IGES엔 "트리 노드" 개념이 없음 - 항상 0
        self.welds = 0
        self.coord_ok = 0             # 좌표를 따로 안 씀 - 항상 0
        self.coord_fail = 0
        self.rel_surface_welds = 0    # REL_SURFACE 자체를 안 씀
        self.hits = 0                 # 판넬조합을 찾은 용접점 수
        self.notes = []


class IgesExtractionResult:
    def __init__(self):
        self.ok = False
        self.error = ''
        self.cancelled = False
        self.stats = None
        self.base = ''
        self.temp_base = ''
        self.final_csv = ''
        self.elapsed = 0.0
        self.captured_image_dir = ''
        self.capture_note = ''
        # 사양표를 캡처 이미지로 넣은 경우, OCR 결과를 xlsx로 남긴 경로.
        # (gui/worker.py가 채운다. 이미지 입력이 아니면 빈 문자열)
        self.spec_ocr_path = ''
        # 3D 미리보기용 STL 경로 - 판넬 형상을 다시 읽지 않고 이미 메쉬화된
        # parser.panels_data의 shape를 그대로 재사용해서 만든다(추가 IGES
        # 읽기 없음). 못 만들었으면 빈 문자열(미리보기 버튼 비활성화).
        self.preview_stl_path = ''
        self.structure_json = ''      # IGES Type402 ASSY/용접조합 구조 메타데이터


# CSV 컬럼. 앞 7개는 condition_engine/weld_point_db.py가 실제로 읽는 규격이고,
# 뒤 2개(overlap_expected/weld_point_no)는 IgesParser가 추가로 알려주는 참고
# 정보다 - weld_point_db는 DictReader로 읽어서 모르는 컬럼은 그냥 무시하므로
# 같이 남겨도 안전하고, 겹수가 안 맞을 때 원인을 눈으로 확인할 수 있다.
CSV_SCHEMA_VERSION = 'v7.1-stack-axis'

CSV_FIELDS = [
    'weld_no', 'weld_name', 'panel_no', 'part_number',
    'material', 'thickness', 'distance',
    'support_type', 'support_rank', 'support_solutions',
    'stack_dx', 'stack_dy', 'stack_dz',
    'overlap_expected', 'weld_point_no', 'structure_combo', 'weld_assy_families', 'source',
]


def run_iges_extraction(doc_path, max_hit_mm=5.0, progress=None, cancel=None,
                        output_dir=None, **_ignored):
    """IGES 파일(doc_path) 하나를 파싱 -> 판넬 이미지 캡처 -> CSV 저장까지.

    max_hit_mm: 이 거리 안에 있는 판넬을 전부 후보로 남긴다. IgesParser는
    겹수에 맞춰 미리 자르지 않고 근처 판넬을 다 넘겨주는 설계라(어느 조합이
    맞는지는 사양표 필터가 정한다), 여기서 값을 좁히면 사양표가 고를 후보
    자체가 사라진다 - 그래서 v3 CLI(run_iges_xcaf.py)와 같은 기본값을 쓴다.

    output_dir: 지정하면 캡처 이미지를 도면 옆이 아니라 이 폴더 밑
    images/에 저장한다(GUI의 "저장 폴더"와 같은 값 - 용접조건표도 그
    폴더에 저장되므로 결과물을 한 곳에 모아둘 수 있다). None이면 예전처럼
    도면과 같은 폴더에 둔다.
    """
    progress = progress or (lambda *a, **k: None)
    cancel = cancel or (lambda: False)
    result = IgesExtractionResult()
    t0 = time.perf_counter()
    preview_thread = None

    def log(msg, done=None, total=None, stage=None):
        # IgesParser 안의 개별 루프(판넬 메쉬화/용접점 분석)는 자기 카운트를
        # 넘겨준다 - 그걸 그대로 흘려보내야 GUI 퍼센트가 그 루프 도는 동안도
        # 조금씩 올라간다(예전엔 항상 done=0/total=None으로 고정해서 이
        # 단계에서 숫자가 안 움직였다 - 실제로 지적받음).
        progress(stage or 'extract', done if done is not None else 0, total, msg)

    try:
        progress('extract', 0, None, f'{os.path.basename(doc_path)} 분석 시작')
        parser = IgesParser(doc_path, max_hit_mm=max_hit_mm, progress_callback=log)
        weld_results = parser.run()

        if cancel():
            result.cancelled = True
            result.error = '사용자가 취소했습니다.'
            return result

        stats = IgesExtractionStats()
        stats.welds = len(parser.weld_entities)
        stats.hits = len(weld_results)
        result.stats = stats

        base = os.path.splitext(doc_path)[0]
        result.base = base
        # 구조 메타데이터·미리보기 STL·결과 CSV의 실제 저장 위치. output_dir이
        # 있으면(=GUI의 "저장 폴더", worker.py가 도면마다 하위 폴더까지 만들어
        # 넘겨준다) 그 폴더에, 없으면 예전처럼 도면과 같은 폴더에 둔다 - 결과물이
        # 저장 폴더 쪽과 도면 원본 쪽에 반반 흩어져 있던 걸 한 곳으로 모은다.
        out_dir = output_dir if output_dir else os.path.dirname(base)
        out_base = os.path.join(out_dir, os.path.basename(base))
        # 사양표의 ASSY 품번을 실제 단품으로 전개할 때 condition_engine이
        # 사용할 구조 메타데이터. 도면별 자동 생성이며 특정 차종/품번에 의존하지 않는다.
        if getattr(parser, 'structure_metadata', None):
            structure_json = out_base + '_iges_structure.json'
            save_structure_metadata(parser.structure_metadata, structure_json)
            result.structure_json = structure_json

        # CSV/STL/이미지를 전부 out_dir(저장 폴더 쪽)에 모은다. 여기에 base를 넣으면
        # worker.py의 _cleanup_temp_dirs가 os.path.dirname(temp_base) 즉 도면들이
        # 들어있는 폴더 자체를 rmtree하게 된다 - 정리 대상에서 아예 빼기
        # 위해 빈 문자열로 둔다.
        result.temp_base = ''

        # 3D 미리보기 - parser.panels_data는 이미 메쉬화까지 끝난 shape라
        # 여기서 IGES를 다시 읽지 않는다(모듈 iges_preview.py 참고, 다시
        # 읽으면 실제 도면 규모에서 몇 분씩 걸린다). 그래도 판넬이 많은
        # 도면은 STL로 합쳐 쓰는 것 자체가 몇 초~몇십 초 걸릴 수 있어서,
        # 메인 흐름에서 그냥 기다리면 "IGES 추출" 단계가 끝나고도 한참
        # 캡처가 안 시작하는 것처럼 보였다(실제로 지적받음 - 3D 미리보기
        # 넣고 나서 체감 속도가 확 느려짐). 그래서 별도 스레드로 돌리고
        # 캡처는 바로 시작한다 - 미리보기 하나 늦게 뜨는 건 괜찮아도 전체
        # 진행이 그것 때문에 막히면 안 된다. 서브프로세스가 먼저 끝나버려
        # 스레드가 중간에 끊기지 않도록 finally에서 반드시 join한다.
        # STL 미리보기 스레드와 아래 캡처 루프(메인 스레드)가 같은
        # parser.panels_data의 shape 객체를 동시에 건드릴 수 있다 -
        # export_shapes_preview_stl은 이미 있는 메쉬(triangulation)를
        # 읽기만 하지만, render_panel이 내부적으로 쓰는 OCC의
        # DisplayShape()는 그 shape에 처음 표시될 때 필요하면 메쉬를
        # 새로 만들어(mutate) 붙인다 - OCC의 TopoDS 구조는 스레드 세이프가
        # 보장되지 않으므로, 같은 shape을 두 스레드가 동시에 건드리면
        # 레이스가 날 수 있다(코드 리뷰에서 지적됨). shape을 만지는
        # 구간만 락으로 감싸 절대 동시에 안 겹치게 한다 - 캡처는 여전히
        # 미리보기 스레드를 기다리지 않고 바로 시작하고, 어쩌다 같은
        # 순간에 겹칠 때만 아주 잠깐(밀리초 단위) 순서를 기다린다.
        shape_lock = threading.Lock()

        if parser.panels_data:
            preview_path = out_base + '_preview.stl'
            shapes = [p['shape'] for p in parser.panels_data]

            def _export_preview():
                try:
                    with shape_lock:
                        ok = export_shapes_preview_stl(shapes, preview_path)
                    if ok:
                        result.preview_stl_path = preview_path
                        progress('preview_ready', 0, None, preview_path)
                except Exception as e:
                    # 3D 미리보기는 부가 기능이라 실패해도 전체 추출을 막지
                    # 않는다 - 다만 원인까지 완전히 삼키면 나중에 "왜 3D가
                    # 안 뜨지"를 못 쫓아가므로 최소한 로그는 남긴다.
                    progress('extract', 0, None, f'3D 미리보기 생성 실패(무시하고 계속): {e}')

            preview_thread = threading.Thread(target=_export_preview, daemon=False)
            preview_thread.start()

        img_dir = os.path.join(out_dir, 'images')
        rendered = set()
        if parser.panels_data:
            # 같은 품번이 여러 번 나올 때(개별 판넬 + 그걸 포함한 상위
            # 어셈블리 등) 어느 걸 남길지 - 예전엔 그냥 먼저 나온 걸
            # 썼는데, 독립 CLI 스크립트(run_iges_image_capture.py)는 이미
            # "bbox_volume이 가장 작은 걸 남긴다(상위 어셈블리/중복 제외)"
            # 로 되어 있었다(코드 리뷰에서 GUI/CLI 결과가 다를 수 있다고
            # 지적됨) - 같은 품번이면 더 작은 형상이 실제 개별 판넬이고
            # 큰 쪽이 그걸 포함한 어셈블리일 가능성이 높아서, CLI 쪽 기준을
            # GUI에도 그대로 맞춘다.
            target_panels = {}
            for p in parser.panels_data:
                part_no = p['info']['part_no']
                if part_no not in target_panels or p['bbox_volume'] < target_panels[part_no]['bbox_volume']:
                    target_panels[part_no] = p

            total_panels = len(target_panels)
            progress('capture', 0, total_panels, '판넬 이미지 자동 캡처 중')
            os.makedirs(img_dir, exist_ok=True)
            renderer = OffscreenRenderer()
            for idx, (part_no, p_data) in enumerate(target_panels.items(), 1):
                if cancel():
                    result.cancelled = True
                    result.error = '사용자가 취소했습니다.'
                    return result
                img_path = os.path.join(img_dir, f'{part_no}.png')
                with shape_lock:
                    renderer.render_panel(p_data['shape'], img_path, color=p_data.get('color'))
                rendered.add(part_no)
                progress('capture', idx, total_panels, f'{part_no} 캡처')

        if rendered:
            result.captured_image_dir = img_dir
        else:
            result.capture_note = '캡처할 판넬을 찾지 못해 이미지 없이 진행합니다.'

        progress('csv', 0, None, '결과 CSV 저장 중')
        out_csv = out_base + '_weld_panel_result.csv'
        with open(out_csv, 'w', encoding='utf-8-sig', newline='') as f:
            # extrasaction='ignore' - IgesParser 결과 dict에는 OCC 쉐이프 참조
            # (_weld_shape/_panel_shape)처럼 CSV로 남기면 안 되는 키가 들어있고
            # 앞으로도 늘어날 수 있다. 매번 pop()으로 쫓아가면 하나 빠질 때마다
            # 저장이 통째로 깨지므로 모르는 키는 조용히 버린다.
            required_stack_fields = {'stack_dx', 'stack_dy', 'stack_dz'}
            missing_stack_fields = required_stack_fields - set(CSV_FIELDS)
            if missing_stack_fields:
                raise RuntimeError(
                    f'CSV schema missing stack-axis fields: {sorted(missing_stack_fields)}'
                )
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS, extrasaction='ignore')
            writer.writeheader()
            writer.writerows(weld_results)
            progress('csv', 100, None,
                     f'CSV schema {CSV_SCHEMA_VERSION}: stack-axis columns written')
        result.final_csv = out_csv
        result.ok = True

    except Exception as e:  # noqa: BLE001 - GUI가 원인이 뭐든 화면에 보여줘야 한다
        # 비전문가도 읽고 무슨 상황인지는 알 수 있게(실제로 요청받음) 쉬운
        # 문장을 앞에 붙이고, 원래 메시지는 괄호로 뒤에 남긴다.
        result.error = f'도면 파일을 처리하다가 문제가 생겼습니다. (자세한 내용: {e})'
    finally:
        # 취소/예외로 일찍 return하는 경로까지 포함해서 항상 여기서
        # 기다린다 - 안 그러면 서브프로세스가 먼저 종료되면서 스레드가
        # 중간에 끊겨 STL이 반쯤 쓰인 채로 남을 수 있다.
        if preview_thread is not None:
            preview_thread.join()
        result.elapsed = time.perf_counter() - t0

    return result
