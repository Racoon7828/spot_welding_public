# -*- coding: utf-8 -*-
"""multiprocessing.Process가 새 인터프리터에서 실제로 실행하는 진입점들.

IGES 파싱(OCC)과 OCR(PaddleOCR)은 네이티브 코드가 오래 GIL을 쥐고 있어서,
QThread로 돌려도 메인(UI) 스레드까지 같이 렉이 걸렸다(다른 UI 조작이
버벅이고, 취소 버튼도 바로 안 먹힘 - 실제로 겪음). 완전히 별도 OS
프로세스로 떼어내면 GIL이 아예 안 얽혀서 그 프로세스가 뭘 하든 GUI는
항상 반응하고, 취소도 프로세스를 바로 kill해서 즉시 먹힌다.

Windows(spawn 방식)는 자식 프로세스가 완전히 새로 시작돼서, 부모가
런타임에 sys.path.insert()로 끼워둔 extraction/condition_engine 경로를
그대로 못 물려받는다. 그래서 실행 함수 자체를 다른 모듈에서 pickle해
넘기지 않고, 이 모듈이 sys.path부터 다시 잡은 뒤 필요한 걸 import해서
실행한다 - Process(target=...)는 항상 이 파일에 있는 함수만 가리킨다.
"""
import os
import sys
import traceback

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for _sub in ('extraction', 'condition_engine'):
    _p = os.path.join(_ROOT, _sub)
    if _p not in sys.path:
        sys.path.insert(0, _p)


def iges_extraction_target(doc_path, max_hit_mm, output_dir, progress_queue, cancel_event, result_queue):
    """IGES 파일 하나를 파싱해 ExtractionResult를 result_queue로 돌려준다.

    progress_queue: (stage, done, total, msg) 튜플을 계속 흘려보낸다.
    cancel_event: 세팅되면 다음 체크포인트에서 협조적으로 멈춘다(기존
    동작 그대로 - 판넬 캡처 루프 등 일부 지점만 체크한다). 그것과 별개로
    호출부(gui/subprocess_runner.py)는 이 프로세스 자체를 kill해서 체크포인트를
    기다리지 않고 즉시 멈출 수 있다 - 그게 이 분리의 핵심 이유다.

    output_dir: GUI의 "저장 폴더" - 캡처 이미지를 도면 옆이 아니라 이
    폴더 밑에 담게 하려고 그대로 전달한다(run_iges_extraction 참고).
    """
    try:
        from iges_extraction import run_iges_extraction

        def progress(stage, done, total, msg):
            try:
                progress_queue.put((stage, done, total, msg))
            except Exception:
                pass

        def cancel():
            return cancel_event.is_set()

        result = run_iges_extraction(
            doc_path, max_hit_mm=max_hit_mm, progress=progress, cancel=cancel,
            output_dir=output_dir)
        result_queue.put(('ok', result))
    except Exception as e:                       # noqa: BLE001 - 원인 그대로 부모에 전달
        result_queue.put(('error', str(e), traceback.format_exc()))


def ocr_target(image_paths, known_part_numbers, save_xlsx_path, progress_queue,
                cancel_event, result_queue):
    """사양표 이미지를 OCR해서 {사양: {품번: 수량}}과 요약을 돌려준다.

    save_xlsx_path를 주면 이 프로세스 안에서 바로 xlsx로도 저장한다 -
    write_last_ocr_spec_xlsx()가 참조하는 마지막 OCR 결과(전역 상태)가
    이 프로세스 메모리 안에만 있어서, 부모 프로세스로 넘어간 뒤에는
    저장할 수 없기 때문이다.

    cancel_event: OCR 내부에는 취소 체크포인트가 없어서(이미지 1장 단위로
    끊기엔 한 장 자체가 오래 걸림) 여기서는 안 쓴다. 호출부
    (gui/subprocess_runner.py의 _run_in_subprocess)가 이 프로세스를 통째로 kill해서
    취소하므로, 시그니처 자리만 맞춰둔다(progress_queue/cancel_event/
    result_queue가 항상 마지막 3개 위치 인자여야 _run_in_subprocess가
    공용으로 동작한다).
    """
    try:
        import spec_image_reader as sir

        specs = sir.load_spec_images(image_paths, known_part_numbers=known_part_numbers)
        summary = sir.last_ocr_summary()

        saved_path = None
        if save_xlsx_path:
            try:
                saved_path = sir.write_last_ocr_spec_xlsx(save_xlsx_path)
            except Exception:
                saved_path = None   # 저장 실패해도 OCR 결과 자체는 넘긴다

        result_queue.put(('ok', {
            'specs': specs,
            'summary': summary,
            'saved_path': saved_path,
        }))
    except Exception as e:                       # noqa: BLE001
        result_queue.put(('error', str(e), traceback.format_exc()))
