# -*- coding: utf-8 -*-
"""GUI 정식 진입점 (pywebview 버전).

사용법:
    python gui/app.py

이 파일이 하는 일은 껍데기(HTML/CSS/JS, gui/web/)를 띄우고, 화면과 실제
추출/조건표 로직(worker.WebWorker) 사이를 이어주는 것뿐이다 -
로직 자체는 손 안 댔다.
"""
import base64
import ctypes
import dataclasses
import http.server
import json
import multiprocessing
import os
import secrets
import socketserver
import sys
import threading
from datetime import datetime

# Windows 인증서 저장소의 ASN1 손상 오류 방지 패치 (gui/app.py와 동일)
try:
    import ssl
    import certifi
    _orig_load_default_certs = ssl.SSLContext.load_default_certs

    def _safe_load_default_certs(self, purpose=ssl.Purpose.SERVER_AUTH):
        try:
            _orig_load_default_certs(self, purpose)
        except Exception:
            try:
                self.load_verify_locations(cafile=certifi.where())
            except Exception:
                pass

    ssl.SSLContext.load_default_certs = _safe_load_default_certs
except Exception:
    pass

import webview
from webview.dom import DOMEventHandler

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from worker import start_in_thread  # noqa: E402
import server_client  # noqa: E402 - worker가 condition_engine을 sys.path에 넣어둔 뒤라야 됨
from generate_report import _ensure_writable, OutputFileInUse  # noqa: E402
from tesseract_installer import (  # noqa: E402
    find_tesseract, discover_latest_installer, download_installer,
    installer_local_path, launch_installer,
)

_HERE = os.path.dirname(os.path.abspath(__file__))


def _resources_root():
    """gui/web(HTML/CSS/JS + 아이콘)의 기준 폴더.

    PyInstaller onedir 빌드에서는 소스 트리 그대로가 아니라 sys._MEIPASS
    (내부 _internal 폴더) 밑에 gui/web이 들어간다 - 이걸 빌드본 exe 옆
    (_app_base_dir() 기준)으로 잘못 찾으면 화면/아이콘이 조용히(try/except로
    무시됨) 빠진다(예전 PySide6 GUI에서 실제로 겪었던 문제라 똑같이 맞춘다)."""
    if getattr(sys, 'frozen', False):
        return os.path.join(sys._MEIPASS, 'gui')
    return _HERE


_WEB_DIR = os.path.join(_resources_root(), 'web')
_ICON_ICO = os.path.join(_WEB_DIR, 'icon.ico')


def _app_base_dir():
    """소스 실행/PyInstaller 빌드 둘 다에서 output/ 등 사용자 산출물 경로
    기준을 맞춘다 - 빌드본에서는 exe 옆, 소스에서는 저장소 루트."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


_APP_BASE = _app_base_dir()
DEFAULT_OUTPUT_DIR = os.path.join(_APP_BASE, 'output')
_SETTINGS_PATH = os.path.join(_APP_BASE, 'gui_settings.json')
_CLIPBOARD_CACHE_DIR = os.path.join(_APP_BASE, '_clipboard_cache', 'spec')


def _load_settings():
    try:
        with open(_SETTINGS_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def _save_settings(data):
    try:
        with open(_SETTINGS_PATH, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


_MAX_RECENT_ITEMS = 8


def _norm_path(p):
    """같은 파일인지 비교용 - Windows 경로는 대소문자/구분자가 달라도
    같은 파일일 수 있어서(찾아보기로 고를 때와 드래그앤드롭할 때 실제로
    다른 표기로 넘어올 수 있음), 단순 문자열 비교로는 중복 제거가 안
    됐다(실제로 겪음 - 같은 파일이 목록에 두 번 쌓임)."""
    return os.path.normcase(os.path.abspath(p))


def _record_recent(key, paths):
    """도면/사양표 등 최근 사용한 경로를 최신순으로 저장한다(같은 파일을
    반복 쓸 때 다음번엔 클릭 한 번으로 다시 채울 수 있게). key로 목록
    종류를 구분한다('recent_docs', 'recent_specs')."""
    settings = _load_settings()
    recent = settings.get(key, [])
    for p in paths:
        recent = [r for r in recent if _norm_path(r) != _norm_path(p)]
        recent.insert(0, p)
    settings[key] = recent[:_MAX_RECENT_ITEMS]
    _save_settings(settings)


def _record_recent_docs(paths):
    _record_recent('recent_docs', paths)


def _record_recent_specs(paths):
    # 캡처 이미지는 일회성 붙여넣기라 대상이 아니다 - 재사용 가치가 있는
    # 사양표 엑셀만 기록한다.
    _record_recent('recent_specs', paths)


def _get_recent_existing(key):
    """저장된 목록에서 이제 존재하지 않는 파일(옮겨졌거나 지워진 경우)은
    조용히 걸러내고, 걸러낸 결과를 다시 저장해서 다음번엔 이 정리를 또
    안 해도 되게 한다."""
    settings = _load_settings()
    recent = [p for p in settings.get(key, []) if os.path.isfile(p)]
    if recent != settings.get(key, []):
        settings[key] = recent
        _save_settings(settings)
    return recent


def _use_bundled_paddle_models():
    """gui/app.py와 동일 - 빌드에 같이 담은 PaddleOCR 모델을 쓰게 한다."""
    if not getattr(sys, 'frozen', False):
        return
    bundled = os.path.join(sys._MEIPASS, 'paddlex_models')
    if not os.path.isdir(bundled):
        return
    home_cache = os.path.join(os.path.expanduser('~'), '.paddlex', 'official_models')
    try:
        if os.path.isdir(home_cache) and os.listdir(home_cache):
            return
        os.makedirs(os.path.dirname(home_cache), exist_ok=True)
        import shutil
        shutil.copytree(bundled, home_cache, dirs_exist_ok=True)
    except Exception:
        pass


# ------------------------------------------------------- 3D 미리보기 STL 로컬 서버
#
# 큰 STL(정점 수백만 개짜리 도면 - 판넬을 다 합친 미리보기 메쉬)을 base64로
# 인코딩해서 JS-Python RPC(JSON)로 통째로 보내던 방식(load_preview_stl)이
# 실측 파일 하나에 10~30초씩 걸렸다(GUI 로그에 [3D] 타이밍을 찍어서 직접
# 잼 - 파싱은 워커로 옮겨서 1~2초인데 "파일 수신" 단계만 압도적으로 컸다).
# base64는 원본보다 33% 커지고, 그 큰 문자열을 JSON으로 감싸 RPC로 보내는
# 자체가 무겁다 - 대신 파일을 그냥 HTTP로 직접 서빙하고 JS(워커 안에서)가
# fetch()로 받게 하면 그 오버헤드가 전부 없어진다.
#
# 토큰으로만 서빙한다(경로를 직접 안 받음) - get_preview_stl_url()이 우리가
# 이미 만들어낸(신뢰할 수 있는) 절대경로에 대해서만 토큰을 발급하므로,
# 이 서버 자체는 "발급된 적 있는 파일만" 내보낼 수 있다(임의 경로 읽기 불가).
_local_file_server_port = None
_local_file_tokens = {}
_local_file_lock = threading.Lock()


class _LocalFileHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass   # 콘솔이 이미 다른 진행 로그로 바쁘다 - 요청 로그는 안 남긴다

    def do_GET(self):
        token = self.path.rsplit('/', 1)[-1]
        with _local_file_lock:
            path = _local_file_tokens.get(token)
        if not path or not os.path.isfile(path):
            self.send_response(404)
            self.end_headers()
            return
        try:
            with open(path, 'rb') as f:
                data = f.read()
        except OSError:
            self.send_response(500)
            self.end_headers()
            return
        self.send_response(200)
        self.send_header('Content-Type', 'application/octet-stream')
        self.send_header('Content-Length', str(len(data)))
        # 이 서버는 pywebview가 페이지를 서빙하는 내장 서버와 포트가 달라서
        # (다른 origin) CORS 헤더 없이는 워커의 fetch()가 응답을 못 읽는다 -
        # 127.0.0.1에만 바인딩돼 외부에서 접근 불가능하고, 토큰이 발급된
        # 파일만 내보내므로(임의 경로 읽기 불가) 전체 허용해도 안전하다.
        self.send_header('Access-Control-Allow-Origin', '*')
        self.end_headers()
        self.wfile.write(data)


class _LocalFileServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True


def _ensure_local_file_server():
    global _local_file_server_port
    if _local_file_server_port is not None:
        return _local_file_server_port
    server = _LocalFileServer(('127.0.0.1', 0), _LocalFileHandler)
    _local_file_server_port = server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return _local_file_server_port


def _register_local_file(path):
    """path를 한 번 받아갈 수 있는 URL로 등록한다(토큰은 매번 새로 발급 -
    재사용 안 함). 토큰이 무한정 쌓이지 않도록 너무 많아지면 오래된 것부터
    방어적으로 정리한다(정상 사용에서는 도면 하나당 토큰 하나뿐이라 사실상
    발생 안 함)."""
    token = secrets.token_urlsafe(16)
    with _local_file_lock:
        _local_file_tokens[token] = path
        if len(_local_file_tokens) > 200:
            for old_token in list(_local_file_tokens)[:100]:
                _local_file_tokens.pop(old_token, None)
    port = _ensure_local_file_server()
    return f'http://127.0.0.1:{port}/{token}'


class Api:
    """JS(gui/web/app.js)가 window.pywebview.api.<메서드>(...)로 부르는
    파이썬 쪽 창구. 여기서 하는 일은 얇게 유지한다 - 실제 로직은
    worker.WebWorker(추출/조건표)나 표준 라이브러리(파일 다이얼로그,
    os.startfile) 그대로 위임."""

    def __init__(self, window):
        self._window = window
        self._worker = None
        self._thread = None

    # -------------------------------------------------------- 파일/폴더 선택

    def browse_files(self, multiple, file_types):
        dialog_type = webview.OPEN_DIALOG
        result = self._window.create_file_dialog(
            dialog_type, allow_multiple=bool(multiple), file_types=tuple(file_types))
        return list(result) if result else []

    def browse_folder(self):
        result = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        return result[0] if result else None

    def default_output_dir(self):
        return DEFAULT_OUTPUT_DIR

    # -------------------------------------------------------- 테마(다크/라이트)

    def get_theme(self):
        return _load_settings().get('theme', 'dark')

    def save_theme(self, theme):
        settings = _load_settings()
        settings['theme'] = theme
        _save_settings(settings)

    def get_recent_docs(self):
        return _get_recent_existing('recent_docs')

    def get_recent_specs(self):
        return _get_recent_existing('recent_specs')

    # -------------------------------------------------------- Tesseract OCR 설치
    # gui/tesseract_installer.py 그대로 재사용 - 순수 파이썬 함수라(Qt 의존
    # 없음, 옛 PySide6 GUI의 TesseractDownloadWorker만 지웠다) 그대로 부르면
    # 된다. 다운로드는 시간이 걸리므로(수십 MB) 백그라운드 스레드에서 돌리고
    # 진행률/완료는 evaluate_js로 JS에 직접 알린다 - start_run과 같은 패턴.

    def check_tesseract(self):
        return dataclasses.asdict(find_tesseract())

    def install_tesseract(self):
        def _run():
            try:
                filename, url, _ = discover_latest_installer()
                destination = installer_local_path(_APP_BASE, filename)

                def on_progress(done, total):
                    self._window.evaluate_js(
                        f'window.onTesseractProgress({json.dumps(done)}, {json.dumps(total)})')

                path = download_installer(destination, progress_callback=on_progress, download_url=url)
                launch_installer(path)
                self._window.evaluate_js(f'window.onTesseractInstallResult({json.dumps({"ok": True})})')
            except Exception as e:
                self._window.evaluate_js(
                    f'window.onTesseractInstallResult({json.dumps({"ok": False, "error": str(e)})})')

        threading.Thread(target=_run, daemon=True).start()

    def open_path(self, path):
        if path and os.path.exists(path):
            os.startfile(path)   # Windows 전용 - 이 프로젝트는 Windows 고정 환경

    def load_preview_stl(self, path):
        """3D 미리보기 STL을 base64로 읽어 돌려준다. read_file_base64와 이유가
        같다(아래 참고) - three.js STLLoader.parse()가 base64 디코딩한 바이트를
        그대로 받는다.

        ⚠️ 정점 수백만 개짜리 큰 STL에서 이 경로가 10~30초씩 걸리는 게
        실측으로 확인됐다 - 지금은 get_preview_stl_url()(HTTP 직접 서빙)을
        대신 쓴다. 이 메서드는 옛 호출부 호환용으로 남겨둔다."""
        return self.read_file_base64(path)

    def get_preview_stl_url(self, path):
        """3D 미리보기 STL을 base64/RPC로 안 보내고, HTTP로 직접 받아갈 수
        있는 임시 URL만 돌려준다. JS 쪽(stl_worker.js)이 이 URL을 fetch()로
        직접 받는다 - base64 인코딩(33% 부풀림)과 그 큰 문자열을 JSON으로
        감싸 RPC로 보내는 오버헤드가 없어져서, load_preview_stl 대비 큰
        도면일수록 압도적으로 빠르다(실측: 1,100만 정점짜리가 31초 -> 대부분
        1초 미만으로 단축 예상 - 자세한 배경은 이 함수를 쓰는 stl_worker.js/
        app.js의 fetchAndParseStl 주석 참고)."""
        if not path or not os.path.isfile(path):
            return None
        return _register_local_file(path)

    def read_file_base64(self, path):
        """로컬 파일(이미지 등)을 base64로 읽어 돌려준다.

        pywebview가 로컬 콘텐츠를 file://가 아니라 내장 HTTP 서버(Bottle,
        webview.util.is_local_url/has_local_urls 참고)로 서빙하기 때문에,
        페이지 쪽에서 <img src="file:///..."> 로 로컬 파일을 직접 가리키면
        출처가 달라(http -> file) 브라우저가 막아서 그림이 깨져 보인다
        (실제로 겪음 - 사양표 캡처 이미지 썸네일/크게보기가 항상 안 보였음).
        이 함수는 그냥 함수 반환값(RPC)이라 그 제약을 안 받는다 - JS 쪽이
        받은 base64를 data: URI로 바로 <img src>에 넣는다."""
        try:
            with open(path, 'rb') as f:
                return base64.b64encode(f.read()).decode('ascii')
        except Exception:
            return None

    def save_clipboard_image(self, base64_png):
        """Ctrl+V로 붙여넣은 사양표 캡처(옛 PySide6 SpecInputWidget의
        paste_clipboard_image와 같은 기능)를 로컬 PNG로 저장하고 경로를
        돌려준다 - OCR 서브프로세스는 파일 경로로만 입력을 받는다(메모리
        상의 이미지를 직접 못 넘긴다)."""
        try:
            os.makedirs(_CLIPBOARD_CACHE_DIR, exist_ok=True)
            stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
            path = os.path.join(_CLIPBOARD_CACHE_DIR, f'spec_clipboard_{stamp}.png')
            with open(path, 'wb') as f:
                f.write(base64.b64decode(base64_png))
            return path
        except Exception:
            return None

    # -------------------------------------------------------- 실행/취소

    def check_locked_outputs(self, doc_paths, output_dir):
        """실행 누르기 전에 결과 파일이 이미 열려 있는지 미리 확인한다.

        예전엔 이 확인이 write_report() 안에만 있어서, 결과 xlsx를 엑셀로
        열어둔 채 실행하면 추출+판넬 캡처(도면에 따라 몇 분)를 전부 끝내고
        나서야 "파일이 열려 있습니다"가 떴다(실제로 지적받음) - 진행 화면도
        안 뜨고 그냥 경고창만 뜨고 실행 자체가 안 되길 원해서, app.js의
        startRun()이 실행 시작 전에 이걸 먼저 부르고 alert()으로 보여준다.
        열려 있는 파일이 하나도 없으면 빈 리스트."""
        output_dir = output_dir or DEFAULT_OUTPUT_DIR
        locked = []
        for doc_path in (doc_paths or []):
            default_name = os.path.basename(os.path.splitext(doc_path)[0]) + '_용접조건표.xlsx'
            report_out_path = (
                os.path.join(output_dir, default_name) if output_dir
                else (os.path.splitext(doc_path)[0] + '_용접조건표.xlsx')
            )
            try:
                _ensure_writable(report_out_path)
            except OutputFileInUse:
                locked.append(report_out_path)
        return locked

    def start_run(self, payload):
        doc_paths = payload.get('doc_paths') or []
        condition_db_paths = payload.get('condition_db_paths') or None
        # 사양표는 도면마다 따로 매칭한다(실제로 요청받음 - 도면 여러 개를
        # 같이 돌릴 때 사양표가 서로 섞이면 안 됨). app.js가
        # {도면경로: {spec: [엑셀...]} 또는 {spec_images: [캡처...]}} 모양으로
        # 보낸다 - 도면별로 gui/worker.py의 WebWorker.spec_by_doc에 그대로
        # 넘긴다(엑셀/이미지는 배타적, condition_engine/spec_filter.py의
        # load_spec이 리스트 첫 항목 확장자로 구분한다).
        spec_by_doc_raw = payload.get('spec_by_doc') or {}
        output_dir = payload.get('output_dir') or DEFAULT_OUTPUT_DIR

        if not doc_paths:
            return {'ok': False, 'error': 'IGES 파일을 하나 이상 지정하세요.'}

        # 이전 실행이 아직 안 끝난 상태(취소 안 누르고 바로 도면 바꿔서 다시
        # 실행하는 경우)에서 새로 시작하면, 이전 워커 스레드가 살아있는 채로
        # 새 워커와 동시에 돌면서 둘 다 doc_id 0,1...을 재사용해 콜백이
        # 뒤섞인다 - 새 실행의 진행률 창에 이전 실행 진행 상황이 섞여 들어와
        # 반영이 안 되는 것처럼 보이는 버그였다(실제로 겪음). 새로 시작하기
        # 전에 이전 워커를 확실히 멈추고 스레드가 끝날 때까지 기다린다.
        if self._worker is not None:
            self._worker.request_cancel()
            if self._thread is not None:
                self._thread.join()
            self._worker = None
            self._thread = None

        _record_recent_docs(doc_paths)
        all_spec_excels = [p for entry in spec_by_doc_raw.values() for p in (entry.get('spec') or [])]
        if all_spec_excels:
            _record_recent_specs(all_spec_excels)
        os.makedirs(output_dir, exist_ok=True)

        condition_db = None
        if condition_db_paths:
            condition_db = condition_db_paths[0] if len(condition_db_paths) == 1 else condition_db_paths

        spec_by_doc = {}
        for doc_path, entry in spec_by_doc_raw.items():
            spec_images = entry.get('spec_images') or None
            spec_paths = entry.get('spec') or None
            if spec_images or spec_paths:
                spec_by_doc[doc_path] = spec_images if spec_images else spec_paths

        def on_progress(doc_id, stage, done, total, detail):
            total_js = 'null' if total is None else json.dumps(total)
            self._window.evaluate_js(
                f'window.onProgress({doc_id}, {json.dumps(stage)}, {json.dumps(done)}, '
                f'{total_js}, {json.dumps(detail)})')

        def on_stage_changed(doc_id, stage):
            self._window.evaluate_js(f'window.onStageChanged({doc_id}, {json.dumps(stage)})')

        def on_docs_registered(labels):
            self._window.evaluate_js(f'window.onDocsRegistered({json.dumps(labels)})')

        def on_doc_started(doc_id, label, index, total):
            self._window.evaluate_js(
                f'window.onDocStarted({doc_id}, {json.dumps(label)}, {index}, {total})')

        def on_doc_finished(doc_id, result):
            self._window.evaluate_js(
                f'window.onDocFinished({doc_id}, {json.dumps(_serialize_result(result))})')

        def on_doc_requeued(doc_id, reason):
            self._window.evaluate_js(f'window.onDocRequeued({doc_id}, {json.dumps(reason)})')

        def on_finished(results):
            payload = [_serialize_result(r) for r in results]
            self._window.evaluate_js(f'window.onFinished({json.dumps(payload)})')
            self._worker = None
            self._thread = None
            _flash_taskbar_icon(self._window)

        self._worker, self._thread = start_in_thread(
            doc_paths, condition_db, output_dir,
            spec_by_doc=spec_by_doc,
            on_progress=on_progress,
            on_stage_changed=on_stage_changed,
            on_docs_registered=on_docs_registered,
            on_doc_started=on_doc_started,
            on_doc_finished=on_doc_finished,
            on_doc_requeued=on_doc_requeued,
            on_finished=on_finished,
        )
        return {'ok': True}

    def cancel_run(self):
        if self._worker is not None:
            self._worker.request_cancel()

    def rewire_doc_spec_dropzones(self):
        """app.js가 도면별 사양표 줄(#doc-spec-rows)을 다시 그릴 때마다
        불러서, 새로 생긴 미니 드롭존들에 실제 OS 드래그앤드롭 파일 경로
        수신을 다시 연결한다(_wire_doc_spec_dropzones 참고)."""
        _wire_doc_spec_dropzones(self._window)

    # -------------------------------------------------------- 업로드 탭(서버 연동)
    # server_client의 세 함수(check_health/diagnose_upload/commit_upload)를
    # 그대로 호출해서 dict나 None을 돌려줄 뿐, 판정/문구 조립 로직은 전부
    # JS(app.js) 쪽에 있다(파이썬 쪽은 얇게 유지).

    def check_health(self):
        return server_client.check_health()

    def diagnose_upload(self, file_path):
        return server_client.diagnose_upload(file_path)

    def commit_upload(self, token, drawing, replace):
        return server_client.commit_upload(token, drawing, user_name=None, replace=bool(replace))

    # -------------------------------------------------------- 창 제어(타이틀바)

    def win_minimize(self):
        self._window.minimize()

    def win_toggle_maximize(self):
        # pywebview에 "지금 최대화 상태인가"를 직접 물어보는 API가 없어서
        # (state 프로퍼티가 플랫폼마다 다르게 채워짐) 여기서 직접 추적한다.
        if getattr(self, '_maximized', False):
            self._window.restore()
            self._maximized = False
        else:
            self._window.maximize()
            self._maximized = True

    def win_close(self):
        self._window.destroy()


def _serialize_result(result):
    """IgesExtractionResult -> JS가 그대로 읽을 수 있는 dict. 화면(app.js의
    onFinished)이 실제로 쓰는 필드만 뽑는다."""
    stats = result.stats
    return {
        'doc_label': getattr(result, 'doc_label', ''),
        'cancelled': result.cancelled,
        'ok': result.ok,
        'error': result.error,
        'elapsed': result.elapsed,
        'welds': stats.welds if stats else 0,
        'hits': stats.hits if stats else 0,
        'captured_image_dir': getattr(result, 'captured_image_dir', ''),
        'final_csv': result.final_csv,
        'report_path': getattr(result, 'report_path', '') or '',
        'preview_stl_path': getattr(result, 'preview_stl_path', '') or '',
    }


_DROP_ZONES = (('#dz-doc', 'doc'), ('#dz-condition', 'condition'), ('#dz-upload', 'upload'))


def _wire_drop_zone(window, selector, kind):
    """OS 탐색기에서 실제로 끌어다 놓은 파일의 진짜 경로를 JS로 넘긴다.

    브라우저 표준 드래그앤드롭은 File 객체만 주고 전체 경로는 주지
    않는다(보안상 당연함) - 근데 pywebview의 EdgeChromium(Windows) 백엔드는
    WebView2의 FilesDropped 채널로 실제 경로를 따로 받아서, 파일명이 같은
    File 객체에 pywebviewFullPath로 채워준다(webview.util.js_bridge_call).
    이 매칭이 되려면 반드시 webview.dom의 Element.on('drop', ...)으로
    등록해야 한다 - 순수 JS addEventListener로는 이 경로를 못 받는다."""
    def handler(event):
        files = (event.get('dataTransfer') or {}).get('files') or []
        paths = [f['pywebviewFullPath'] for f in files if f.get('pywebviewFullPath')]
        if paths:
            window.evaluate_js(f'window.onFilesDropped({json.dumps(kind)}, {json.dumps(paths)})')

    el = window.dom.get_element(selector)
    if el is not None:
        el.on('drop', DOMEventHandler(handler, prevent_default=True, stop_propagation=True))


def _wire_doc_spec_dropzones(window):
    """도면별 사양표 미니 드롭존(.dz-doc-spec)은 도면을 넣고 뺄 때마다
    app.js(renderDocSpecRows)가 DOM을 통째로 새로 그려서, 위 _wire_drop_zone
    처럼 창 뜰 때 한 번만 연결해두는 방식이 안 통한다(그때는 아직 도면이
    하나도 없어서 이 칸 자체가 없다). 그래서 app.js가 다시 그릴 때마다
    Api.rewire_doc_spec_dropzones()를 통해 이 함수를 다시 부른다 - 매번 새
    DOM 노드라 중복 연결 걱정은 없다(예전 노드는 그냥 사라짐).
    어느 도면 칸인지는 el.attributes의 data-doc-path로 구분한다."""
    for el in window.dom.get_elements('.dz-doc-spec'):
        doc_path = (el.attributes or {}).get('data-doc-path')
        if not doc_path:
            continue

        def handler(event, _doc_path=doc_path):
            files = (event.get('dataTransfer') or {}).get('files') or []
            paths = [f['pywebviewFullPath'] for f in files if f.get('pywebviewFullPath')]
            if paths:
                window.evaluate_js(
                    f'window.onDocSpecFilesDropped({json.dumps(_doc_path)}, {json.dumps(paths)})')

        el.on('drop', DOMEventHandler(handler, prevent_default=True, stop_propagation=True))


class _FLASHWINFO(ctypes.Structure):
    _fields_ = [
        ('cbSize', ctypes.c_uint),
        ('hwnd', ctypes.c_void_p),
        ('dwFlags', ctypes.c_uint),
        ('uCount', ctypes.c_uint),
        ('dwTimeout', ctypes.c_uint),
    ]


def _flash_taskbar_icon(window):
    """실행 완료 알림 - 다른 창을 보고 있는 동안 처리가 끝나면 작업표시줄
    아이콘이 깜빡인다(실제로 요청받음). winforms 백엔드는 window.native가
    실제 폼 객체라 .Handle로 HWND를 바로 얻을 수 있다(webview/platforms/
    winforms.py가 내부적으로 쓰는 것과 동일한 방식). 이미 앱을 보고 있는
    중이면(포그라운드) 깜빡일 필요가 없어서 건너뛴다. FLASHW_TIMERNOFG를
    쓰면 사용자가 창을 클릭해 포그라운드로 올 때 윈도우가 알아서 멈춘다 -
    따로 멈추는 코드가 필요 없다."""
    if sys.platform != 'win32':
        return
    try:
        hwnd = window.native.Handle.ToInt32()
        user32 = ctypes.windll.user32
        if user32.GetForegroundWindow() == hwnd:
            return
        FLASHW_TRAY = 0x00000002
        FLASHW_TIMERNOFG = 0x0000000C
        info = _FLASHWINFO(ctypes.sizeof(_FLASHWINFO), hwnd, FLASHW_TRAY | FLASHW_TIMERNOFG, 0, 0)
        user32.FlashWindowEx(ctypes.byref(info))
    except Exception:
        pass


def _setup_drag_drop(window):
    """dragover의 기본 동작 취소(드롭 허용 표시)와 드래그 중 테두리 강조는
    app.js가 순수 JS로 처리한다 - 여기서는 실제 파일 경로를 뽑아 JS로
    넘기는 것만 담당한다. webview.start(func=...)로 호출되므로 창이 생성된
    뒤 별도 스레드에서 돈다 - 페이지 로드가 끝나기 전에 querySelector가
    빈 결과를 받지 않도록 loaded 이벤트를 기다린다."""
    window.events.loaded.wait()
    for selector, kind in _DROP_ZONES:
        _wire_drop_zone(window, selector, kind)


class _IO_COUNTERS(ctypes.Structure):
    _fields_ = [
        ('ReadOperationCount', ctypes.c_uint64), ('WriteOperationCount', ctypes.c_uint64),
        ('OtherOperationCount', ctypes.c_uint64), ('ReadTransferCount', ctypes.c_uint64),
        ('WriteTransferCount', ctypes.c_uint64), ('OtherTransferCount', ctypes.c_uint64),
    ]


class _JOBOBJECT_BASIC_LIMIT_INFORMATION(ctypes.Structure):
    _fields_ = [
        ('PerProcessUserTimeLimit', ctypes.c_int64), ('PerJobUserTimeLimit', ctypes.c_int64),
        ('LimitFlags', ctypes.c_uint32), ('MinimumWorkingSetSize', ctypes.c_size_t),
        ('MaximumWorkingSetSize', ctypes.c_size_t), ('ActiveProcessLimit', ctypes.c_uint32),
        ('Affinity', ctypes.c_size_t), ('PriorityClass', ctypes.c_uint32),
        ('SchedulingClass', ctypes.c_uint32),
    ]


class _JOBOBJECT_EXTENDED_LIMIT_INFORMATION(ctypes.Structure):
    _fields_ = [
        ('BasicLimitInformation', _JOBOBJECT_BASIC_LIMIT_INFORMATION),
        ('IoInfo', _IO_COUNTERS), ('ProcessMemoryLimit', ctypes.c_size_t),
        ('JobMemoryLimit', ctypes.c_size_t), ('PeakProcessMemoryUsed', ctypes.c_size_t),
        ('PeakJobMemoryUsed', ctypes.c_size_t),
    ]


def _kill_children_on_exit():
    """강제종료(taskkill /F 등, 정상 종료가 아니라 atexit이 안 도는 경우)돼도
    도면 처리 자식 프로세스(추출/OCR, gui/subprocess_runner.py가 daemon=True
    로 띄움)가 안 남고 같이 죽게, 지금 프로세스를 KILL_ON_JOB_CLOSE Job에
    묶어둔다(실제로 요청받음). Job의 마지막 핸들이 닫힐 때(=이 프로세스가
    어떤 식으로든 완전히 끝날 때) Windows가 알아서 Job에 속한 프로세스를
    전부 죽여준다. 자식이 생기기 전에(즉 도면 처리 시작보다 훨씬 전, 창
    띄우기도 전) 해야 한다 - 이 프로세스가 Job에 들어간 "이후"에 뜨는
    자식만 자동으로 같은 Job에 포함된다. 구형 Windows에서 이미 다른 Job에
    속해 있는 등 실패해도 조용히 넘어간다 - 그래도 기존처럼 정상 종료
    시에는 daemon 정리가 그대로 동작한다."""
    if sys.platform != 'win32':
        return
    try:
        # HANDLE은 64비트 환경에서 포인터 크기라 restype/argtypes를 안 밝히면
        # ctypes 기본값(32비트 int)으로 잘려서 넘어간다 - AssignProcessToJobObject가
        # "핸들이 잘못됐다"며 조용히 실패만 하고 예외는 안 났다(실제로 겪음,
        # 반환값 체크 안 하면 하나도 안 티가 남). 그래서 여기선 반환값도 확인한다.
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel32.CreateJobObjectW.restype = ctypes.c_void_p
        kernel32.CreateJobObjectW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        kernel32.GetCurrentProcess.restype = ctypes.c_void_p
        kernel32.AssignProcessToJobObject.restype = ctypes.c_int
        kernel32.AssignProcessToJobObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        kernel32.SetInformationJobObject.restype = ctypes.c_int
        kernel32.SetInformationJobObject.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p, ctypes.c_uint32]

        job = kernel32.CreateJobObjectW(None, None)
        if not job:
            return
        info = _JOBOBJECT_EXTENDED_LIMIT_INFORMATION()
        info.BasicLimitInformation.LimitFlags = 0x00002000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        JobObjectExtendedLimitInformation = 9
        if not kernel32.SetInformationJobObject(
                job, JobObjectExtendedLimitInformation, ctypes.byref(info), ctypes.sizeof(info)):
            return
        kernel32.AssignProcessToJobObject(job, kernel32.GetCurrentProcess())
    except Exception:
        pass


def main():
    _use_bundled_paddle_models()

    if sys.platform == 'win32':
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                'ajin.spot_welding.gui.1')
        except Exception:
            pass
        _kill_children_on_exit()

    window = webview.create_window(
        '도면 정보 추출 및 용접 조건 자동 입력 시스템',
        url=os.path.join(_WEB_DIR, 'index.html'),
        width=1040, height=1000, min_size=(760, 560),
        frameless=True, easy_drag=False,   # 커스텀 타이틀바를 직접 그리므로 (index.html #title-bar)
        background_color='#14171c',
    )
    api = Api(window)
    window.expose(
        api.browse_files, api.browse_folder, api.default_output_dir, api.open_path,
        api.check_locked_outputs, api.start_run, api.cancel_run, api.rewire_doc_spec_dropzones,
        api.load_preview_stl, api.get_preview_stl_url, api.read_file_base64, api.save_clipboard_image,
        api.check_health, api.diagnose_upload, api.commit_upload,
        api.get_theme, api.save_theme, api.get_recent_docs, api.get_recent_specs,
        api.check_tesseract, api.install_tesseract,
        api.win_minimize, api.win_toggle_maximize, api.win_close,
    )
    # winforms(Windows) 백엔드는 이 icon 인자를 창 아이콘 + 작업표시줄 아이콘
    # 둘 다에 쓴다(webview/platforms/winforms.py) - docstring엔 "GTK/QT 전용"
    # 이라 써 있지만 실제 코드는 Windows에서도 그대로 읽는다.
    icon = _ICON_ICO if os.path.isfile(_ICON_ICO) else None
    webview.start(_setup_drag_drop, (window,), icon=icon)


if __name__ == '__main__':
    multiprocessing.freeze_support()
    main()
