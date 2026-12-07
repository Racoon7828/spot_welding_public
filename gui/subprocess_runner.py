# -*- coding: utf-8 -*-
"""IGES 파싱(OCC)·OCR(PaddleOCR)을 별도 프로세스로 돌리는 공용 유틸리티.

원래 옛 PySide6 GUI의 worker.py에 있던 걸 그대로 뺐다 - 이 부분은 Qt에
의존하지 않는 순수 multiprocessing/queue 코드라, pywebview 쪽(지금의
gui/worker.py)도 그대로 쓸 수 있었다. PySide6 GUI를 정리하면서 그
worker.py는 지웠지만 이 부분만 따로 남긴다.

IGES 파싱(OCC)·OCR(PaddleOCR)은 네이티브 코드가 오래 GIL을 쥐고 있어서,
같은 프로세스 안에서 돌리면(스레드로만 분리해도) UI 전체가 같이 렉이
걸렸다(다른 조작이 버벅이고, 취소 버튼도 바로 안 먹힘 - 실제로 겪음).
완전히 별도 OS 프로세스로 떼어내면 GIL이 아예 안 얽혀서 그 프로세스가
뭘 하든 GUI는 항상 반응하고, 취소도 프로세스를 바로 kill해서 즉시 먹힌다.

Windows(spawn 방식)는 자식 프로세스가 완전히 새로 시작돼서, 부모가
런타임에 sys.path.insert()로 끼워둔 extraction/condition_engine 경로를
그대로 못 물려받는다. 그래서 실행 함수 자체를 pickle해 넘기지 않고,
gui/subprocess_targets.py가 sys.path부터 다시 잡은 뒤 필요한 걸
import해서 실행한다 - Process(target=...)는 항상 그 파일에 있는 함수만
가리킨다.
"""
import multiprocessing as mp
import queue as _queue
import time

try:
    import psutil
except ImportError:
    psutil = None

_MP_CTX = mp.get_context('spawn')

# 용접점에서 이 거리(mm) 안에 있는 판넬을 전부 조합 후보로 남긴다.
# IgesParser는 겹수에 맞춰 미리 자르지 않고 근처 판넬을 다 넘겨주는 설계라
# (어느 조합이 맞는지는 사양표 필터가 정한다) 여기서 좁히면 사양표가 고를
# 후보 자체가 사라진다 - v3 CLI(run_iges_xcaf.py)와 같은 기본값을 쓴다.
MAX_HIT_MM = 5.0

# 자식 프로세스 진행 상황을 얼마나 자주 확인할지. 너무 짧으면 폴링
# 자체가 낭비고, 너무 길면 취소 버튼 반응이 늦어 보인다 - 100ms면 사람
# 눈에는 즉시로 느껴지면서 낭비도 적다.
_POLL_INTERVAL_SEC = 0.1


def _run_in_subprocess(target, args, on_progress, is_cancelled, peak_mb_holder=None):
    """target을 별도 프로세스로 돌리고, 끝날 때까지 진행률을 흘려보낸다.

    args는 (..., progress_queue, cancel_event, result_queue) 형태로
    호출부가 이미 큐/이벤트까지 채워서 넘긴다(target마다 인자 순서가
    달라서 여기서 강제로 맞추지 않는다).

    peak_mb_holder: [0.0] 같은 1칸짜리 리스트를 넘기면 자식 프로세스의
    실측 최대 메모리(RSS, MB)를 거기 채워 넣는다(여러 도면 동시 처리 시
    "이 파일 크기면 대략 얼마나 먹더라"를 실측치로 갱신하는 데 씀 -
    gui/worker.py 참고). psutil이 없으면 조용히 0으로 둔다.

    반환: ('ok', 값) 또는 ('cancelled', None) 또는 ('error', 메세지, 트레이스백)
    """
    progress_queue, cancel_event, result_queue = args[-3], args[-2], args[-1]
    proc = _MP_CTX.Process(target=target, args=args, daemon=True)
    proc.start()

    _ps_proc = None
    if peak_mb_holder is not None and psutil is not None:
        try:
            _ps_proc = psutil.Process(proc.pid)
        except Exception:
            _ps_proc = None

    cancelled = False
    try:
        while True:
            # 판넬/용접점 하나마다 메시지를 넣는 호출부가 있어서(iges_parser.py),
            # 자식이 폴링 주기(100ms)보다 빨리 큐를 채우면 쌓인 걸 전부
            # on_progress(=evaluate_js, 동기 IPC)로 하나씩 쏘게 된다 - 도면이
            # 크면 한 번에 수백~수천 번 몰아쳐서 UI가 그동안 그대로 멈췄다
            # (실제로 겪음: "실행하면 렉이 많이 걸림"). 큐에 쌓인 건 전부
            # 비우되(메모리에 안 남게), 같은 stage가 연속으로 이어진
            # 구간은 그 구간의 **마지막 항목 하나만** 부른다 - 중간 항목은
            # 어차피 곧바로 최신 값으로 덮어써질 진행률 표시라 건너뛰어도
            # 화면상 손해가 없다.
            #
            # 처음엔 이번 폴링 주기에서 아예 "가장 최근 항목 하나만"
            # 부르게 짰었는데, 그러면 stage가 잠깐 다른 값으로 끼어드는
            # 한 번짜리 이벤트(preview_ready - IGES 분석이 끝나는 순간
            # 3D 미리보기가 준비됐다는 신호, extraction/iges_extraction.py
            # 참고)가 앞뒤로 몰려오는 capture 진행 메시지들 사이에 묻혀서
            # 통째로 버려질 수 있었다 - 실제로 겪음: 여러 도면을 이어
            # 돌릴 때 두 번째 도면부터 3D 미리보기가 안 뜸(운 나쁘게
            # preview_ready가 이번 폴링 배치의 "마지막 항목"이 아니면
            # 그대로 사라졌다). stage가 바뀌는 경계는 절대 안 건너뛰도록,
            # "연속된 같은 stage"만 마지막 것으로 합치는 방식으로 고쳤다 -
            # preview_ready처럼 자기만의 stage를 가진 항목은 앞뒤 stage와
            # 다르므로 항상 자기 자리를 지킨다.
            drained = False
            batch = []
            while True:
                try:
                    item = progress_queue.get_nowait()
                except _queue.Empty:
                    break
                drained = True
                batch.append(item)

            collapsed = []
            for item in batch:
                if collapsed and collapsed[-1][0] == item[0]:
                    collapsed[-1] = item
                else:
                    collapsed.append(item)
            for item in collapsed:
                on_progress(*item)

            if _ps_proc is not None:
                try:
                    rss_mb = _ps_proc.memory_info().rss / (1024 * 1024)
                    if rss_mb > peak_mb_holder[0]:
                        peak_mb_holder[0] = rss_mb
                except Exception:
                    pass

            if not result_queue.empty():
                break

            if is_cancelled() and not cancelled:
                # 진짜 즉시 취소 - 다음 체크포인트를 기다리지 않고 프로세스
                # 자체를 죽인다. 이게 이 구조로 바꾼 핵심 이유다.
                cancelled = True
                cancel_event.set()
                proc.terminate()

            if cancelled and not proc.is_alive():
                break

            # 사용자가 취소한 게 아닌데도 자식이 죽어있으면(OCC 네이티브
            # 크래시 등 - 파이썬 예외로 안 잡히고 프로세스 자체가 그냥
            # 사라지는 경우) result_queue는 영원히 안 채워진다. 이 체크가
            # 없으면 위쪽 sleep 루프가 그대로 무한 대기해서, 화면엔 마지막
            # 진행 메시지만 남은 채 0%에서 영원히 멈춰있는 것처럼 보인다
            # (실제로 겪음: 큰 IGES 파일에서 진행이 안 됨). 죽은 걸 감지하면
            # 바로 빠져나가 아래 "결과 없이 종료" 에러로 처리한다.
            if not cancelled and not proc.is_alive():
                break

            if not drained:
                time.sleep(_POLL_INTERVAL_SEC)
    finally:
        proc.join(timeout=5)
        if proc.is_alive():
            proc.kill()
            proc.join(timeout=5)

    if cancelled and result_queue.empty():
        return ('cancelled', None)

    try:
        outcome = result_queue.get_nowait()
    except _queue.Empty:
        return ('error', '작업 프로세스가 결과 없이 종료됐습니다.', '')

    return outcome
