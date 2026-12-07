# -*- coding: utf-8 -*-
"""IGES 추출 -> 판넬 이미지 캡처 -> 조건표 생성을 순서대로 도는 백그라운드
작업 (pywebview GUI 전용).

pywebview는 Qt 이벤트루프가 없으므로, 진행상황을 Signal.emit 대신
생성자로 받은 콜백 함수를 직접 불러서 넘긴다. 무거운 작업(IGES 파싱/OCR)을
별도 프로세스로 돌려 GUI가 안 멈추게 하는 구조(_run_in_subprocess)는
gui/subprocess_runner.py 공용 유틸리티를 쓴다.

도면이 여러 개면 동시에 처리한다(스케줄러는 WebWorker.run() 참고) - 도면
하나짜리 실행은 예전과 똑같이 그냥 곧바로 시작된다.
"""
import csv
import os
import re
import shutil
import sys
import threading
import time

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', 'extraction'))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', 'condition_engine'))

from subprocess_runner import _run_in_subprocess, MAX_HIT_MM, _MP_CTX  # noqa: E402
from iges_extraction import IgesExtractionResult                  # noqa: E402
from lookup import WeldConditionLookup, default_condition_db_paths  # noqa: E402
from spec_filter import check_weld_spec_coverage                  # noqa: E402
from weld_point_db import read_weld_points                       # noqa: E402
from generate_report import (                                     # noqa: E402
    write_report, write_spec_reports, OutputFileInUse,
    read_weld_numbers_from_template, TemplateReadError, _ensure_writable,
)
from subprocess_targets import iges_extraction_target, ocr_target  # noqa: E402

try:
    import psutil
except ImportError:
    psutil = None


def _noop(*_args, **_kwargs):
    pass


def _next_versioned_doc_dir(parent_dir, doc_stem):
    """parent_dir(저장 폴더) 밑에 <doc_stem>_v1, <doc_stem>_v2, ... 형태로
    다음 버전 폴더 경로를 돌려준다(폴더는 호출부가 실제로 os.makedirs로
    만든다). 같은 도면을 다시 돌려도 결과를 덮어쓰지 않고 실행마다 버전으로
    구분해서 남기기 위함."""
    os.makedirs(parent_dir, exist_ok=True)
    pattern = re.compile(re.escape(doc_stem) + r'_v(\d+)$')
    max_n = 0
    for name in os.listdir(parent_dir):
        m = pattern.fullmatch(name)
        if m and os.path.isdir(os.path.join(parent_dir, name)):
            max_n = max(max_n, int(m.group(1)))
    return os.path.join(parent_dir, f'{doc_stem}_v{max_n + 1}')


def _read_coverage_metadata(csv_path):
    """추출 CSV에서 커버리지에 필요한 두 컬럼만 메모리로 읽는다.

    WeldPoint/PanelRow 기존 dataclass를 바꾸지 않기 위한 최소 수정이다.
    결과 Excel은 읽지 않으며, CSV 인코딩 흔들림도 기존 weld_point_db와 같은
    순서로 흡수한다. 반환 키는 정확한 weld_name이다.
    """
    encodings = ('utf-8-sig', 'cp949', 'euc-kr', 'utf-8', 'latin-1')
    last_error = None
    for enc in encodings:
        try:
            with open(csv_path, encoding=enc, newline='') as f:
                reader = csv.DictReader(f)
                if not reader.fieldnames:
                    return {}

                def norm(name):
                    return str(name or '').strip().lower().replace(' ', '_').replace('-', '_')

                fields = {norm(name): name for name in reader.fieldnames}
                weld_name_col = fields.get('weld_name') or fields.get('용접점명') or fields.get('용접점')
                weld_point_no_col = fields.get('weld_point_no')
                overlap_col = fields.get('overlap_expected')
                if not weld_name_col:
                    return {}

                out = {}
                for row in reader:
                    weld_name = str(row.get(weld_name_col) or '').strip()
                    if not weld_name:
                        continue
                    out.setdefault(weld_name, {
                        'weld_point_no': str(row.get(weld_point_no_col) or '').strip() if weld_point_no_col else '',
                        'overlap_expected': row.get(overlap_col) if overlap_col else None,
                    })
                return out
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    if last_error:
        raise last_error
    return {}


def _write_spec_coverage_csv(path, coverage):
    """선택적 진단 CSV. 실패해도 보고서 생성에는 영향을 주지 않는다."""
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(['weld_point_no', 'weld_name', 'covered', 'matched_specs', '사양별_reason'])
        for item in (coverage.get('details') or {}).values():
            reasons = '; '.join(f'{spec}:{reason}' for spec, reason in (item.get('reasons') or {}).items())
            writer.writerow([
                item.get('weld_point_no', ''),
                item.get('weld_name', ''),
                'Y' if item.get('covered') else 'N',
                ', '.join(item.get('matched_specs') or []),
                reasons,
            ])


# ------------------------------------------------------- 동시 처리 스케줄러 설정
#
# 도면 하나(IGES 파싱 등)는 이미 별도 OS 프로세스로 도는데(subprocess_runner),
# 그 프로세스가 끝나길 기다리는 폴링 루프 자체는 파이썬 스레드에서 돈다 -
# 그 스레드는 대부분 sleep 상태라 GIL을 거의 안 쥐므로, 여러 도면을 각자
# 스레드에 태우면 실제로 병렬 처리된다(run() 참고).
#
# 다만 도면 하나가 크기에 따라 메모리를 수백MB~수GB까지 먹을 수 있어서
# (실측: 169MB 파일 571MB, 1.3GB 파일 6.6GB - 크기 대비 배율이 갈수록
# 가팔라짐) 무작정 다 동시에 돌리면 시스템이 스와핑으로 느려지거나 메모리
# 부족으로 죽을 수 있다. 그래서 3중 안전장치를 둔다:
#
#   1) HARD_MAX_CONCURRENT - CPU 코어 기준 절대 상한. 메모리 여유와
#      무관하게 이 이상은 안 돈다.
#   2) 크기 기반 사전 필터 - 파일 크기로 이 도면이 대략 얼마나 메모리를
#      먹을지 추정해서(_estimate_peak_mb), 추정치가 _SOLO_PEAK_MB(3GB)를
#      넘으면 다른 도면과 동시 실행 자체를 안 하고 "혼자" 돈다. 이 추정
#      배율은 도면이 끝날 때마다 실측치로 갱신된다(_update_ratio) - 처음엔
#      보수적으로 시작해서 점점 정확해진다.
#   3) 메모리 사용률(%) 실시간 감시 - soft(70%) 밑일 때만 새 도면을
#      admit하고(예방), hard(90%)를 넘으면 최후 수단으로 가장 최근에
#      시작한 도면을 kill해서 재시도 큐로 돌린다. kill은 사용자가 명시적
#      으로 "최후의 수단으로 하고 싶다"고 요청한 부분이라, 2)번 사전
#      필터로 애초에 위험한 조합을 최대한 안 만들어서 3)까지 갈 일이
#      거의 없게 한다.
HARD_MAX_CONCURRENT = min(4, os.cpu_count() or 2)
_MEM_SOFT_PCT = 70.0     # 이 밑일 때만 새 도면 admit
_MEM_HARD_PCT = 90.0     # 이 넘으면 kill(최후 수단)
_MEM_RESUME_PCT = 65.0   # kill 후 이 밑으로 내려와야 다시 admit(진동 방지용 히스테리시스)
_SOLO_PEAK_MB = 3072.0   # 추정 피크가 이걸 넘으면 다른 도면과 동시 실행 금지
_MAX_RETRY_PER_DOC = 2   # 같은 도면이 이 횟수 넘게 kill당하면 포기하고 오류로 확정
_SCHED_TICK_SEC = 1.0

_SIZE_BUCKET_CUTOFF_MB = 1000  # 이 밑은 'small' 배율, 위는 'large' 배율
_DEFAULT_RATIO_SMALL = 3.3   # 1000MB 이하 파일의 "크기 대비 피크메모리" 배율 초기값(실측 기준:
                              # 169/262/327/822MB 파일 모두 배율 3.1~3.4로 거의 일정했음)
_DEFAULT_RATIO_LARGE = 5.5   # 1000MB 초과 - 실측(1.3GB 파일)상 배율이 5.1로 갑자기 튀어서
                              # 보수적으로 좀 더 높게 잡음. (처음엔 경계를 800MB로 잡았다가 822MB
                              # 파일까지 'large' 배율로 과대추정돼 3GB 기준을 넘겨 불필요하게
                              # "혼자 실행" 처리되는 문제가 실제로 발견돼 1000MB로 올림.)
_ratio_lock = threading.Lock()
_learned_ratio = {'small': _DEFAULT_RATIO_SMALL, 'large': _DEFAULT_RATIO_LARGE}


def _file_size_mb(path):
    try:
        return os.path.getsize(path) / (1024 * 1024)
    except OSError:
        return 0.0


def _size_bucket(size_mb):
    return 'large' if size_mb > _SIZE_BUCKET_CUTOFF_MB else 'small'


def _estimate_peak_mb(path):
    size_mb = _file_size_mb(path)
    with _ratio_lock:
        ratio = _learned_ratio[_size_bucket(size_mb)]
    return size_mb * ratio


def _update_ratio(path, peak_mb):
    """도면 하나가 끝날 때마다 실측 배율로 추정 공식을 갱신한다 - 관측
    하나로 확 안 튀도록 지수이동평균(가중치 0.4)으로 반영한다."""
    size_mb = _file_size_mb(path)
    if size_mb <= 0 or peak_mb <= 0:
        return
    bucket = _size_bucket(size_mb)
    observed_ratio = peak_mb / size_mb
    with _ratio_lock:
        _learned_ratio[bucket] = _learned_ratio[bucket] * 0.6 + observed_ratio * 0.4


def _mem_percent():
    """psutil이 없으면(설치 안 됨) 메모리 기반 제어를 그냥 끈다 - HARD_MAX_CONCURRENT
    상한만으로 돈다. 0.0을 돌려주면 아래 admit 조건(< soft)은 항상 참이 된다."""
    if psutil is None:
        return 0.0
    try:
        return psutil.virtual_memory().percent
    except Exception:
        return 0.0


class WebWorker:
    """실행은 run() 하나(별도 스레드에서 돌려야 함 - start_in_thread() 참고).
    성공/실패 상관없이 on_finished가 마지막에 딱 한 번 불린다.

    doc_id는 self.doc_paths의 인덱스(0-based)를 그대로 쓴다 - 도면이 여러
    개일 때 어느 도면의 이벤트인지 콜백에서 구분하는 용도(진행률/스테이지/
    시작/완료/재시도 콜백 전부 doc_id를 첫 인자로 받는다)."""

    def __init__(self, doc_paths, condition_db_path, output_dir,
                weld_template_path=None, spec_by_doc=None, similar_threshold=None,
                image_dir=None, spec_sheets=False,
                on_progress=None, on_stage_changed=None,
                on_docs_registered=None, on_doc_started=None,
                on_doc_finished=None, on_doc_requeued=None,
                on_finished=None):
        self.doc_paths = list(doc_paths)
        # 2026-09-01 v3 이식: 비워두면 레포 고정 폴더(data/raw/condition_db/)를
        # 자동으로 읽는다 - GUI에서 매번 조건표 파일을 고르지 않아도 되게.
        self.condition_db_path = condition_db_path or default_condition_db_paths()
        # 파일 이름이 아니라 "저장할 폴더"만 받는다 - 파일명은 항상
        # <도면이름>_용접조건표.xlsx로 자동으로 정해진다(도면이 몇 개든
        # 동일하게 적용됨). None이면 도면과 같은 폴더에 저장한다.
        self.output_dir = output_dir
        self.weld_template_path = weld_template_path
        # 도면 경로 -> 그 도면 전용 사양표 입력(엑셀 경로 리스트 또는 캡처
        # 이미지 경로 리스트, condition_engine/spec_filter.py의 load_spec
        # 참고) - 도면마다 다른 사양표를 매칭할 수 있어야 해서(실제로
        # 요청받음) 예전처럼 전역 하나(spec_xlsx)가 아니라 도면별 딕셔너리로
        # 받는다. _process_one이 자기 doc_path로 조회해서 쓴다.
        self.spec_by_doc = spec_by_doc or {}
        self.similar_threshold = similar_threshold
        self.image_dir = image_dir
        self.spec_sheets = spec_sheets
        self._cancel = False
        # 도면별 취소 이벤트 - 전체 취소(request_cancel)는 전부 set()하고,
        # 메모리 부족으로 도면 하나만 kill할 때는(run() 참고) 그 도면 것만
        # set()한다. 재시도할 도면은 다음 시도를 위해 새 Event로 갈아끼운다.
        self._doc_cancel = {i: threading.Event() for i in range(len(self.doc_paths))}
        self._lock = threading.Lock()
        # 여러 도면이 같은 output_dir을 쓰면 _image_cache도 전부 공유한다
        # (아래 _cleanup_temp_dirs 주석 참고) - 배치 끝날 때 한 번만 지운다.
        self._image_cache_dirs = set()

        self._on_progress = on_progress or _noop
        self._on_stage_changed = on_stage_changed or _noop
        self._on_docs_registered = on_docs_registered or _noop
        self._on_doc_started = on_doc_started or _noop
        self._on_doc_finished = on_doc_finished or _noop
        self._on_doc_requeued = on_doc_requeued or _noop
        self._on_finished = on_finished or _noop

    def request_cancel(self):
        self._cancel = True
        for ev in self._doc_cancel.values():
            ev.set()

    def _process_one(self, doc_id, doc_path):
        _t0 = time.perf_counter()
        is_cancelled = lambda: self._cancel or self._doc_cancel[doc_id].is_set()  # noqa: E731
        emit = lambda stage, done, total, detail: self._on_progress(  # noqa: E731
            doc_id, stage, done or 0, total, detail)
        stage_changed = lambda stage: self._on_stage_changed(doc_id, stage)  # noqa: E731
        spec_xlsx = self.spec_by_doc.get(doc_path)

        peak_mb = [0.0]

        def _finish(result):
            result.elapsed = time.perf_counter() - _t0
            result.peak_mb = peak_mb[0]
            return result

        # 결과 파일이 엑셀 등에서 열려 있으면 여기서 바로 실패시킨다. 예전엔
        # 이 확인이 write_report() 안(리포트 쓰기 직전)에만 있어서, 파일이
        # 열려 있으면 추출 + 판넬 캡처(도면에 따라 몇 분)를 전부 끝내고 나서야
        # "파일이 열려 있습니다"가 떴다(실제로 지적받음) - 어차피 못 쓸 걸
        # 미리 알 수 있으니 무거운 작업을 시작하기 전에 걸러낸다. 파일 이름은
        # doc_path만으로 정해지므로(추출 결과가 있어야 아는 값이 아님)
        # 여기서 미리 계산해도 아래(298번째 줄 부근)의 실제 계산과 같다.
        doc_stem = os.path.basename(os.path.splitext(doc_path)[0])
        default_name = doc_stem + '_용접조건표.xlsx'
        # 도면마다 결과물(용접조건표·캡처 이미지 등)을 저장 폴더에 다 섞어
        # 두지 않고 <저장폴더>/<도면이름>_v1, <도면이름>_v2, ... 밑에 따로
        # 모은다 - 도면을 여러 개 동시에 처리할 때 같은 품번 캡처 이미지가
        # 서로 덮어써지는 문제(extraction/iges_extraction.py의 img_dir가
        # 저장폴더/images 하나를 전 도면이 공유하던 구조였음)도 폴더를
        # 분리하는 김에 같이 해결되고, 같은 도면을 다시 돌려도 버전 번호가
        # 올라갈 뿐 기존 결과를 덮어쓰지 않는다. 버전 번호 계산(listdir)
        # 자체는 여러 스레드가 같이 건드릴 수 있는 self.output_dir 밑을
        # 보는 것이라 락으로 감싼다.
        doc_output_dir = None
        if self.output_dir:
            with self._lock:
                doc_output_dir = _next_versioned_doc_dir(self.output_dir, doc_stem)
                os.makedirs(doc_output_dir, exist_ok=True)
        precheck_report_out_path = (
            os.path.join(doc_output_dir, default_name) if doc_output_dir
            else (os.path.splitext(doc_path)[0] + '_용접조건표.xlsx')
        )
        try:
            _ensure_writable(precheck_report_out_path)
        except OutputFileInUse:
            result = IgesExtractionResult()
            result.ok = False
            result.error = (
                f'용접조건표 파일이 열려 있어 저장할 수 없습니다: {precheck_report_out_path}\n'
                '엑셀에서 닫고 다시 시도하세요.'
            )
            return _finish(result)

        stage_changed('extract')

        progress_q = _MP_CTX.Queue()
        cancel_event = _MP_CTX.Event()
        result_q = _MP_CTX.Queue()
        extract_peak = [0.0]
        outcome = _run_in_subprocess(
            iges_extraction_target,
            (doc_path, MAX_HIT_MM, doc_output_dir, progress_q, cancel_event, result_q),
            on_progress=emit,
            is_cancelled=is_cancelled,
            peak_mb_holder=extract_peak,
        )
        peak_mb[0] = max(peak_mb[0], extract_peak[0])

        if outcome[0] == 'cancelled':
            result = IgesExtractionResult()
            result.cancelled = True
            result.error = '사용자가 취소했습니다.'
            return _finish(result)
        if outcome[0] == 'error':
            result = IgesExtractionResult()
            result.ok = False
            # 비전문가도 읽고 무슨 상황인지는 알 수 있게(실제로 요청받음) 쉬운
            # 문장을 앞에 붙이고, 원인 파악에 필요한 원래 메시지는 괄호로
            # 뒤에 남긴다 - "IGES" 같은 개발 용어만 빼고 나머지(원문)는 그대로.
            result.error = f'도면 파일을 처리하다가 문제가 생겼습니다. (자세한 내용: {outcome[1]})'
            return _finish(result)

        result = outcome[1]

        if not result.ok:
            return _finish(result)

        stage_changed('report')
        emit('report', 0, None, '용접조건표 생성 중')
        report_out_path = (
            os.path.join(doc_output_dir, default_name) if doc_output_dir
            else (result.base + '_용접조건표.xlsx')
        )
        try:
            precomputed_specs = None
            # 리스트가 왔다고 무조건 이미지는 아니다 - 엑셀을 여러 개 골라도
            # 리스트로 온다(condition_engine/spec_filter.py의 다중 xlsx
            # 병합 지원 참고). 첫 항목 확장자로 실제 이미지인지 가른다.
            is_image_spec = bool(
                isinstance(spec_xlsx, (list, tuple)) and spec_xlsx
                and not str(spec_xlsx[0]).lower().endswith('.xlsx')
            )

            if is_image_spec:
                stage_changed('spec_ocr')
                emit(
                    'spec_ocr', 0, len(spec_xlsx),
                    f'사양표 이미지 {len(spec_xlsx)}장 인식 준비 중',
                )

                known_part_numbers = {
                    p.part_number
                    for wp in read_weld_points(result.final_csv)
                    for p in wp.panels
                    if p.part_number
                }
                spec_out_path = os.path.join(
                    os.path.dirname(report_out_path),
                    os.path.basename(result.base) + '_사양표_OCR.xlsx',
                )

                ocr_progress_q = _MP_CTX.Queue()
                ocr_cancel_event = _MP_CTX.Event()
                ocr_result_q = _MP_CTX.Queue()
                ocr_peak = [0.0]
                outcome = _run_in_subprocess(
                    ocr_target,
                    (list(spec_xlsx), known_part_numbers, spec_out_path,
                     ocr_progress_q, ocr_cancel_event, ocr_result_q),
                    on_progress=emit,
                    is_cancelled=is_cancelled,
                    peak_mb_holder=ocr_peak,
                )
                peak_mb[0] = max(peak_mb[0], ocr_peak[0])

                if outcome[0] == 'cancelled':
                    result.cancelled = True
                    result.error = '사용자가 취소했습니다.'
                    return _finish(result)
                if outcome[0] == 'error':
                    raise RuntimeError(f'사양표 이미지를 인식하다가 문제가 생겼습니다. (자세한 내용: {outcome[1]})')

                ocr_out = outcome[1]
                precomputed_specs = ocr_out['specs']
                ocr_summary = ocr_out['summary']

                emit(
                    'spec_ocr', ocr_summary.get('images', 0), len(spec_xlsx),
                    (f"인식 완료: 이미지 {ocr_summary.get('images', 0)}장 / "
                     f"사양 {ocr_summary.get('specs', 0)}개 / "
                     f"PART NO {ocr_summary.get('parts', 0)}개"),
                )
                for warning in ocr_summary.get('warnings', [])[:20]:
                    emit('spec_ocr', 0, None, '인식 경고: ' + warning)

                if ocr_out.get('saved_path'):
                    result.spec_ocr_path = ocr_out['saved_path']
                    emit(
                        'spec_ocr', 0, None,
                        '인식된 사양표 저장: ' + os.path.basename(ocr_out['saved_path']),
                    )
                else:
                    emit(
                        'spec_ocr', 0, None,
                        '인식된 사양표 저장 실패(무시하고 계속)',
                    )

            lookup = WeldConditionLookup(
                weld_points_csv=result.final_csv,
                part_master_csv=None,
                condition_db_xlsx=self.condition_db_path,
                spec_xlsx=spec_xlsx,
                similar_threshold=self.similar_threshold,
                precomputed_specs=precomputed_specs,
                structure_json=getattr(result, 'structure_json', None),
            )

            # 사양표가 실제로 읽힌 경우에만 전체 용접점 x 전체 사양 커버리지를
            # 계산한다. 기존 보고서 생성과 완전히 독립된 진단이므로 여기서
            # 예외가 나도 warning만 남기고 아래 write_*_report()는 그대로 진행한다.
            result.spec_coverage = None
            if spec_xlsx and lookup.specs:
                try:
                    coverage_meta = _read_coverage_metadata(result.final_csv)
                    result.spec_coverage = check_weld_spec_coverage(
                        lookup.all_points,
                        lookup.specs,
                        assy_to_parts=lookup.assy_to_parts,
                        assy_variants=lookup.assy_variants,
                        weld_context=lookup.weld_context,
                        weld_metadata=coverage_meta,
                    )
                    coverage_csv = os.path.join(
                        os.path.dirname(report_out_path),
                        os.path.basename(result.base) + '_spec_coverage.csv',
                    )
                    try:
                        _write_spec_coverage_csv(coverage_csv, result.spec_coverage)
                        result.spec_coverage_path = coverage_csv
                    except Exception as coverage_csv_error:  # 진단 파일 실패는 무시
                        emit(
                            'report', 0, None,
                            f'사양 커버리지 CSV 저장 경고: {coverage_csv_error}',
                        )
                except Exception as coverage_error:  # 커버리지 때문에 보고서가 실패하면 안 됨
                    result.spec_coverage = None
                    emit(
                        'report', 0, None,
                        f'사양 커버리지 검사 경고(보고서는 계속 생성): {coverage_error}',
                    )

            weld_numbers = None
            weld_sides = None
            weld_numbers_by_spec = None
            if self.weld_template_path:
                weld_numbers, weld_sides, weld_numbers_by_spec = \
                    read_weld_numbers_from_template(
                        self.weld_template_path,
                        all_weld_numbers=lookup.all_weld_numbers())
            effective_image_dir = self.image_dir or (getattr(result, 'captured_image_dir', '') or None)
            all_panels = [panel for point in lookup.all_points for panel in point.panels]
            all_rel_surface = bool(all_panels) and all(panel.is_rel_surface for panel in all_panels)
            use_spec_sheets = (self.spec_sheets or bool(spec_xlsx)) and not all_rel_surface
            if use_spec_sheets:
                counts = write_spec_reports(report_out_path, lookup, weld_numbers=weld_numbers,
                                            weld_sides=weld_sides,
                                            weld_numbers_by_spec=weld_numbers_by_spec,
                                            image_dir=effective_image_dir,
                                            progress=emit)
            else:
                report_kwargs = {}
                if self.weld_template_path:
                    report_kwargs['template_path'] = self.weld_template_path
                counts = write_report(report_out_path, weld_numbers=weld_numbers,
                                      weld_sides=weld_sides,
                                      weld_numbers_by_sheet=weld_numbers_by_spec,
                                      lookup=lookup,
                                      image_dir=effective_image_dir,
                                      progress=emit,
                                      **report_kwargs)
            result.report_path = report_out_path
            result.report_counts = counts
        except TemplateReadError as e:
            result.ok = False
            result.error = f'용접번호 템플릿을 읽지 못했습니다: {e}'
        except OutputFileInUse:
            result.ok = False
            result.error = (
                f'용접조건표 파일이 열려 있어 저장할 수 없습니다: {report_out_path}\n'
                '엑셀에서 닫고 다시 시도하세요.'
            )
        except Exception as e:  # noqa: BLE001 - GUI는 원인이 뭐든 화면에 보여줘야 한다
            result.ok = False
            result.error = f'용접조건표 생성 중 오류: {e}'

        if result.ok and result.report_path:
            self._cleanup_temp_dirs(result, report_out_path)

        return _finish(result)

    def _cleanup_temp_dirs(self, result, report_out_path):
        """조건표가 완성되면 중간 산출물(_extraction_temp, _image_cache)을 지운다.

        _image_cache는 도면과 별개로 output_dir 기준 경로라, 여러 도면이 같은
        output_dir(저장 폴더)로 실행되면 전부 같은 폴더를 공유한다. 도면을
        동시에 여러 개 처리하는 지금 구조에서 여기서 바로 rmtree하면, 아직
        끝나지 않은 다른 도면이 그 사이 같은 캐시 폴더에 이미지를 쓰다가
        "No such file or directory"로 죽는다(실제로 겪음) - 그래서 즉시
        지우지 않고 모아뒀다가 배치가 전부 끝난 뒤 run()에서 한 번만 지운다.
        """
        if result.temp_base:
            shutil.rmtree(os.path.dirname(result.temp_base), ignore_errors=True)
        if report_out_path:
            cache_dir = os.path.join(
                os.path.dirname(os.path.abspath(report_out_path)), '_image_cache')
            with self._lock:
                self._image_cache_dirs.add(cache_dir)

    def run(self):
        total = len(self.doc_paths)
        labels = [os.path.basename(p) for p in self.doc_paths]
        self._on_docs_registered(labels)

        pending = list(range(total))   # 대기 중인 doc_id 큐(앞쪽이 먼저 시작됨)
        active = {}                    # doc_id -> {'thread', 'finished', 'result', 'started', 'evict_pending'}
        results = {}                   # doc_id -> IgesExtractionResult
        retries = {i: 0 for i in range(total)}
        cooldown_until = 0.0

        def _worker_thread(doc_id):
            doc_path = self.doc_paths[doc_id]
            label = labels[doc_id]
            self._on_doc_started(doc_id, label, doc_id + 1, total)
            try:
                result = self._process_one(doc_id, doc_path)
            except Exception as e:  # noqa: BLE001 - 여기서 놓치면 스케줄러가
                # 이 doc_id를 finished로 못 걷어내 while 루프가 영원히 안
                # 끝난다(실제로 테스트 중 겪음 - 프로세스 스폰 자체가 실패한
                # 경우). 무슨 예외든 "이 도면은 실패로 끝났다"로 만들어서
                # 스케줄러가 계속 진행하게 한다.
                result = IgesExtractionResult()
                result.ok = False
                result.error = f'예상치 못한 오류: {e}'
            result.doc_label = label
            with self._lock:
                active[doc_id]['result'] = result
                active[doc_id]['finished'] = True

        while pending or active:
            if self._cancel:
                pending = []

            # 1) 끝난 스레드 걷어내기
            with self._lock:
                done_ids = [d for d, info in active.items() if info.get('finished')]
            for doc_id in done_ids:
                info = active.pop(doc_id)
                result = info['result']
                evicted = info.get('evict_pending', False)
                if evicted and not self._cancel:
                    retries[doc_id] += 1
                    if retries[doc_id] > _MAX_RETRY_PER_DOC:
                        result.ok = False
                        result.cancelled = False
                        result.error = '메모리 부족으로 처리하지 못했습니다(재시도 초과).'
                        results[doc_id] = result
                        self._on_doc_finished(doc_id, result)
                    else:
                        # 다음 시도를 위해 취소 이벤트를 새로 갈아끼운다(이전
                        # 이벤트는 set() 된 채로 남아있어서 재사용 불가).
                        self._doc_cancel[doc_id] = threading.Event()
                        pending.insert(0, doc_id)
                        self._on_doc_requeued(doc_id, 'memory')
                else:
                    results[doc_id] = result
                    if getattr(result, 'peak_mb', 0):
                        _update_ratio(self.doc_paths[doc_id], result.peak_mb)
                    self._on_doc_finished(doc_id, result)

            if not pending and not active:
                break
            if self._cancel and not pending:
                # 활성 스레드들이 각자 cancel_event로 빠르게 정리되길 기다리는 중
                time.sleep(0.05)
                continue

            now = time.time()

            # 2) admit 판단 - HARD_MAX_CONCURRENT 상한 + 메모리 soft 기준 +
            #    크기 기반 사전 필터(큰 도면은 혼자 돔 - 이미 큰 도면이 돌고
            #    있으면 아무것도 더 못 들어가고, 새로 들어가려는 도면이 큰
            #    도면이면 지금 아무것도 안 돌고 있을 때만 들어간다).
            #    메모리 soft 기준은 "더 추가할지"에만 적용한다 - 지금 아무
            #    것도 안 돌고 있는데(active 비어있음) 이미 시스템 메모리
            #    사용률이 70%를 넘겨져 있으면(다른 프로그램 때문일 수도
            #    있음) 그것 때문에 아예 하나도 못 도는 건 예전(순차 처리)
            #    보다 후퇴하는 것이라 - 그 경우는 soft 기준을 건너뛰고
            #    최소 1개는 돈다(실제로 이 상태에서 테스트하다가 겪음 -
            #    메모리 70% 넘는 PC에서 아무 도면도 안 시작되고 멈춰있었음).
            any_active_solo = any(info.get('solo') for info in active.values())
            if (pending and not self._cancel and len(active) < HARD_MAX_CONCURRENT
                    and now >= cooldown_until and not any_active_solo):
                mem_pct = _mem_percent()
                if psutil is None or not active or mem_pct < _MEM_SOFT_PCT:
                    doc_id = pending[0]
                    solo = _estimate_peak_mb(self.doc_paths[doc_id]) > _SOLO_PEAK_MB
                    if not (solo and active):
                        pending.pop(0)
                        t = threading.Thread(target=_worker_thread, args=(doc_id,), daemon=True)
                        active[doc_id] = {'thread': t, 'finished': False, 'started': now, 'solo': solo}
                        t.start()

            # 3) hard 기준 감시 - 최후 수단으로 가장 최근에 시작한 도면을 kill.
            #    활성 도면이 2개 이상일 때만 의미가 있다(1개짜리를 죽여봐야
            #    메모리는 그 도면 자체가 다 먹는 거라 도움이 안 됨).
            if psutil is not None and len(active) > 1:
                mem_pct = _mem_percent()
                if mem_pct >= _MEM_HARD_PCT:
                    newest_id = max(active, key=lambda d: active[d]['started'])
                    if not active[newest_id].get('evict_pending'):
                        active[newest_id]['evict_pending'] = True
                        self._doc_cancel[newest_id].set()
                        cooldown_until = now + 1e9  # 아래서 실측 사용률 보고 해제(진동 방지)

            if cooldown_until > now and (psutil is None or _mem_percent() < _MEM_RESUME_PCT):
                cooldown_until = 0.0

            time.sleep(_SCHED_TICK_SEC)

        # 배치의 모든 도면이 끝난 뒤에야 공유 _image_cache를 지운다(위
        # _cleanup_temp_dirs 주석 참고) - 도중에 지우면 아직 처리 중인
        # 다른 도면이 같은 캐시 폴더에 쓰다가 죽는다.
        for d in self._image_cache_dirs:
            shutil.rmtree(d, ignore_errors=True)

        ordered = [results[i] for i in range(total) if i in results]
        self._on_finished(ordered)


def start_in_thread(doc_paths, condition_db_path, output_dir, **kwargs):
    """WebWorker를 만들어 데몬 스레드에서 바로 돌린다. (worker, thread)를
    돌려준다 - 호출측이 worker.request_cancel()로 취소를 걸 수 있다."""
    worker = WebWorker(doc_paths, condition_db_path, output_dir, **kwargs)
    thread = threading.Thread(target=worker.run, daemon=True)
    thread.start()
    return worker, thread
