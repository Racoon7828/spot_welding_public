# -*- coding: utf-8 -*-
"""팀 용접조건 서버(도경님 컴퓨터의 Flask 서버)에 예측을 물어보고, 확정된
결과를 기록하는 얇은 클라이언트.

원칙: 이 모듈의 실패가 조건표 생성 자체를 막으면 안 된다. 서버가 꺼져있거나,
네트워크가 안 되거나, 응답이 이상해도 예외를 던지지 않고 조용히 None/False를
돌려준다 - 호출하는 쪽(lookup.py)은 그러면 지금까지 하던 대로(NO_CONDITION 등)
동작한다.

서버 주소는 server_config.json에서 읽는다(팀원마다 접속할 서버가 다를 수 있어서
코드에 박아두지 않음). 그 파일이 없거나 읽기 실패하면 127.0.0.1:5000을 기본값으로
쓴다.

2026-09-03: API 키는 server_config.json이 아니라 같은 폴더의 server_config.local.json
에서 읽는다(있으면 server_config.json 위에 덮어씀). server_config.json은 git에 올라가
있어서 개인 키를 거기 적으면 커밋될 위험이 있다 - server_config.local.json은 gitignore
돼 있다.

2026-09-07: API 키(발급받아야 하는 비밀값) 대신 사원번호를 쓰기로 바꿨다
(도경님 결정 - 편의성 우선, 보안 약화 감수. §대화 2026-09-07,
claude/다펄스_필터_구현_20260903.md §6-5 참고). server_config.local.json의
필드명도 "api_key"에서 "employee_no"로 바뀌었다 - 옛 필드가 남아있어도
그냥 무시되고, 사원번호를 다시 입력해야 한다(GUI가 최초 실행 시 다시
물어본다 - has_employee_no() 참고).
"""
from __future__ import annotations
import json
import os
import urllib.request
import urllib.error
import datetime
import uuid

_DEBUG_LOG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'server_debug.log')


def _debug_log(msg: str):
    """임시 디버그 로그 - GUI가 서버에 실제로 뭘 물어보고 무슨 일이 있었는지
    (URL, 성공/실패, 예외 종류) 눈으로 확인하기 위한 것. 문제 원인 찾고 나면
    지워도 된다. 로그 쓰기 자체가 실패해도(디스크 문제 등) 조용히 무시한다 -
    이것 때문에 리포트 생성이 막히면 안 된다."""
    try:
        with open(_DEBUG_LOG_PATH, 'a', encoding='utf-8') as f:
            f.write(f"{datetime.datetime.now().isoformat(timespec='seconds')} {msg}\n")
    except Exception:
        pass

_CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'server_config.json')
# 개인 API 키 전용 - git에 안 올라간다(server_config.json과 분리한 이유는
# 위 모듈 독스트링 참고).
_LOCAL_CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'server_config.local.json')
_DEFAULT_CONFIG = {"server_url": "http://127.0.0.1:5000", "timeout_sec": 1.5,
                    "enabled": True, "employee_no": None}


def _load_config() -> dict:
    merged = dict(_DEFAULT_CONFIG)
    if os.path.exists(_CONFIG_PATH):
        try:
            with open(_CONFIG_PATH, encoding='utf-8') as f:
                merged.update(json.load(f))
        except Exception:
            pass
    if os.path.exists(_LOCAL_CONFIG_PATH):
        try:
            with open(_LOCAL_CONFIG_PATH, encoding='utf-8') as f:
                merged.update(json.load(f))
        except Exception:
            pass
    return merged


# 리포트 생성 중엔 용접번호 하나당 최대 두 번(predict/log_result) 서버에
# 물어본다 - 도면 하나에 수백 개 용접번호가 있을 수 있는데, 서버가 꺼져
# 있으면 매번 타임아웃(기본 1.5초)을 기다리게 돼 리포트 생성이 몇 분씩
# 느려질 수 있다. 그래서 "연결 자체가 안 됨"(네트워크 문제)을 한 번
# 확인하면 이번 프로세스 동안은 더 시도하지 않고 바로 포기한다. GUI 실행
# 한 번 = 프로세스 하나라 이 플래그는 다음 실행에서 자동으로 초기화된다
# (그때 서버가 켜져 있으면 다시 정상 동작).
_unreachable = False


def _post(path: str, payload: dict):
    global _unreachable
    if _unreachable:
        _debug_log(f"SKIP(회로차단 이미 됨) {path}")
        return None
    cfg = _load_config()
    if not cfg.get('enabled', True):
        _debug_log(f"SKIP(enabled=false) {path}")
        return None
    url = cfg.get('server_url', _DEFAULT_CONFIG['server_url']).rstrip('/') + path
    timeout = cfg.get('timeout_sec', _DEFAULT_CONFIG['timeout_sec'])
    data = json.dumps(payload).encode('utf-8')
    headers = {'Content-Type': 'application/json'}
    employee_no = cfg.get('employee_no')
    if employee_no:
        headers['X-Employee-No'] = employee_no
    req = urllib.request.Request(url, data=data, headers=headers, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode('utf-8')
            _debug_log(f"OK {url} -> {body[:300]}")
            return json.loads(body)
    except urllib.error.HTTPError as e:
        # 서버는 응답했다(연결은 됨) - 이 요청 하나만 실패. 회로차단 안 함.
        _debug_log(f"HTTPError {url} code={e.code} reason={e.reason}")
        return None
    except (urllib.error.URLError, OSError) as e:
        # 연결 자체가 안 됨(서버 꺼짐/네트워크 문제/타임아웃) - 이후 요청은
        # 바로 포기하도록 표시해둔다.
        _unreachable = True
        _debug_log(f"URLError/OSError {url} type={type(e).__name__} err={e}")
        return None
    except Exception as e:
        # 응답은 왔는데 형식이 이상한 경우(JSON 파싱 실패 등) - 연결 문제가
        # 아니므로 회로차단은 안 한다.
        _debug_log(f"기타예외 {url} type={type(e).__name__} err={e}")
        return None


def _post_json_keep_error_body(path: str, payload: dict, min_timeout: float | None = None):
    """_post()와 거의 같지만, 서버가 4xx/5xx로 응답해도 본문(에러 메시지)을
    그대로 돌려준다. /upload/commit처럼 실패 사유를 화면에 보여줘야 하는
    호출에서 쓴다 - predict/log_result 등은 실패 사유를 안 보여주므로
    단순 None을 돌려주는 _post()가 더 적합해 그대로 둔다."""
    global _unreachable
    if _unreachable:
        _debug_log(f"SKIP(회로차단 이미 됨) {path}")
        return None
    cfg = _load_config()
    if not cfg.get('enabled', True):
        _debug_log(f"SKIP(enabled=false) {path}")
        return None
    url = cfg.get('server_url', _DEFAULT_CONFIG['server_url']).rstrip('/') + path
    timeout = cfg.get('timeout_sec', _DEFAULT_CONFIG['timeout_sec'])
    if min_timeout is not None:
        timeout = max(timeout, min_timeout)
    data = json.dumps(payload).encode('utf-8')
    headers = {'Content-Type': 'application/json'}
    employee_no = cfg.get('employee_no')
    if employee_no:
        headers['X-Employee-No'] = employee_no
    req = urllib.request.Request(url, data=data, headers=headers, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode('utf-8')
            _debug_log(f"OK {url} -> {body[:300]}")
            return json.loads(body)
    except urllib.error.HTTPError as e:
        try:
            body = e.read().decode('utf-8')
            _debug_log(f"HTTPError {url} code={e.code} -> {body[:300]}")
            return json.loads(body)
        except Exception:
            _debug_log(f"HTTPError {url} code={e.code} reason={e.reason} (본문 파싱 실패)")
            return None
    except (urllib.error.URLError, OSError) as e:
        _unreachable = True
        _debug_log(f"URLError/OSError {url} type={type(e).__name__} err={e}")
        return None
    except Exception as e:
        _debug_log(f"기타예외 {url} type={type(e).__name__} err={e}")
        return None


def _post_multipart_file(path: str, file_path: str, min_timeout: float = 30.0):
    """/upload/diagnose 전용 - 파일 하나를 multipart/form-data로 올린다.
    이 프로젝트는 stdlib만 쓰는 원칙이라(requests 등 새 의존성을 넣지
    않음) urllib이 기본 지원 안 하는 multipart 인코딩을 직접 만든다."""
    global _unreachable
    if _unreachable:
        _debug_log(f"SKIP(회로차단 이미 됨) {path}")
        return None
    cfg = _load_config()
    if not cfg.get('enabled', True):
        _debug_log(f"SKIP(enabled=false) {path}")
        return None
    url = cfg.get('server_url', _DEFAULT_CONFIG['server_url']).rstrip('/') + path
    timeout = max(cfg.get('timeout_sec', _DEFAULT_CONFIG['timeout_sec']), min_timeout)

    filename = os.path.basename(file_path)
    try:
        with open(file_path, 'rb') as f:
            file_bytes = f.read()
    except OSError as e:
        _debug_log(f"파일 읽기 실패 {file_path} type={type(e).__name__} err={e}")
        return {"ok": False, "errors": [f"파일을 읽을 수 없습니다: {e}"]}

    boundary = uuid.uuid4().hex
    body = (
        f'--{boundary}\r\n'
        f'Content-Disposition: form-data; name="file"; filename="{filename}"\r\n'
        f'Content-Type: application/octet-stream\r\n\r\n'
    ).encode('utf-8') + file_bytes + f'\r\n--{boundary}--\r\n'.encode('utf-8')

    headers = {'Content-Type': f'multipart/form-data; boundary={boundary}'}
    employee_no = cfg.get('employee_no')
    if employee_no:
        headers['X-Employee-No'] = employee_no

    req = urllib.request.Request(url, data=body, headers=headers, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            resp_body = resp.read().decode('utf-8')
            _debug_log(f"OK {url} -> {resp_body[:300]}")
            return json.loads(resp_body)
    except urllib.error.HTTPError as e:
        # 진단 실패(양식 인식 안 됨 등)도 4xx로 오지만 본문에 ok:False +
        # errors가 그대로 들어있다 - 여기서 None을 주면 GUI가 "서버에
        # 연결할 수 없습니다"로 잘못 표시한다.
        try:
            resp_body = e.read().decode('utf-8')
            _debug_log(f"HTTPError {url} code={e.code} -> {resp_body[:300]}")
            return json.loads(resp_body)
        except Exception:
            _debug_log(f"HTTPError {url} code={e.code} reason={e.reason} (본문 파싱 실패)")
            return None
    except (urllib.error.URLError, OSError) as e:
        _unreachable = True
        _debug_log(f"URLError/OSError {url} type={type(e).__name__} err={e}")
        return None
    except Exception as e:
        _debug_log(f"기타예외 {url} type={type(e).__name__} err={e}")
        return None


def get_employee_no() -> str:
    """지금 설정된 사원번호. 없으면 빈 문자열(None 아님 - GUI가 QLineEdit
    초기값으로 그대로 넣기 편하게). 2026-09-07: get_api_key()를 대체한다."""
    return (_load_config().get('employee_no') or '').strip()


def has_local_config() -> bool:
    """사원번호를 이미 한 번 물어봤는지. GUI가 "처음 실행이라 아직 안
    물어봤다"를 판단하는 기준으로 쓴다.

    2026-09-07: 파일 존재 여부만 보던 것에서 'employee_no' 키 존재 여부로
    바꿨다 - 예전 API 키 시절 파일(api_key 필드만 있고 employee_no는 없음)이
    이미 있는 팀원 PC에서, 파일이 있다는 이유만으로 새 팝업이 영영 안 뜨는
    걸 막기 위함이다(그러면 사원번호를 넣을 기회 자체가 없다). employee_no
    키가 있으면(값이 빈 문자열로 저장됐더라도) 이미 새 방식으로 한 번
    물어봤다는 뜻이라 다시 안 묻는다."""
    if not os.path.exists(_LOCAL_CONFIG_PATH):
        return False
    try:
        with open(_LOCAL_CONFIG_PATH, encoding='utf-8') as f:
            return 'employee_no' in json.load(f)
    except Exception:
        return True   # 읽기 실패 시엔 예전처럼 "이미 있다"로 보수적으로 취급


def set_employee_no(employee_no: str) -> bool:
    """사원번호를 server_config.local.json에 저장한다(기존 값이 있으면
    덮어씀). GUI의 최초 실행 팝업/설정 버튼이 호출한다.
    2026-09-03 set_api_key()로 추가됐던 것을 2026-09-07에 사원번호 방식으로
    교체(도경님 결정 - §대화 2026-09-07, claude/다펄스_필터_구현_20260903.md
    §6-5 참고).

    서버 주소 같은 다른 설정과 분리된 파일이라, 여기서 기존 로컬 설정
    파일이 있으면 그 내용을 보존한 채 employee_no 필드만 갱신한다. 성공하면
    True, 폴더 쓰기 권한이 없는 등으로 실패하면 False(예외를 던지지
    않는다 - 이 모듈 전체 원칙과 동일)."""
    data = {}
    if os.path.exists(_LOCAL_CONFIG_PATH):
        try:
            with open(_LOCAL_CONFIG_PATH, encoding='utf-8') as f:
                data = json.load(f)
        except Exception:
            data = {}
    data['employee_no'] = (employee_no or '').strip()
    try:
        with open(_LOCAL_CONFIG_PATH, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        _debug_log(f"set_employee_no 실패 type={type(e).__name__} err={e}")
        return False


# ── 구버전 GUI 호환용 별칭 (2026-09-07) ─────────────────────────────
# condition_engine/*.py는 GUI(exe)가 실행 중 그대로 읽는 순수 파이썬이라
# 파일만 교체하면 재빌드 없이 다음 실행부터 바로 적용되지만, gui/main_window.py는
# PyInstaller로 exe에 컴파일돼 있어서 재빌드해야만 새 이름(get_employee_no/
# set_employee_no)을 호출하는 코드가 실제로 반영된다. 즉 "이 파일 교체 직후 ~
# GUI 재빌드 전" 사이에는 아직 컴파일된 옛 main_window.py가 get_api_key()/
# set_api_key()를 그대로 호출한다 - 이 함수들을 지워버리면 그 사이에
# AttributeError로 앱이 죽는다. 그래서 이름만 바뀐 것으로 취급해 별칭을
# 남겨둔다(동작은 완전히 동일 - 내부적으로 employee_no 필드를 그대로 씀).
# GUI 재빌드가 끝나고 한동안 지나 옛 exe가 안 쓰이는 게 확실해지면 지워도 된다.
def get_api_key() -> str:
    return get_employee_no()


def set_api_key(key: str) -> bool:
    return set_employee_no(key)


def predict(pairs) -> dict | None:
    """pairs: [(재질, 두께), ...] (2~4장).

    반환: {"predicted": True, "values": {"current":.., "time_cy":.., "force":..(있으면)},
           "trained_on": N} 또는, 서버가 없거나/모델이 없거나/실패하면 None."""
    panels = [{"material": m, "thickness": t} for m, t in pairs]
    result = _post('/predict', {"panels": panels})
    if result is None or not result.get('predicted'):
        _debug_log(f"predict() None 반환 - panels={panels} result={result}")
        return None
    return result


def upload_spec(specs, source_file=None, user_name=None, status="확정") -> bool:
    """파싱된 사양표(사양품번 -> {부품품번: 수량})를 팀 서버 DB에 누적
    저장한다. 실패해도 예외 없이 False만 돌려준다(predict/log_result와
    같은 원칙 - 조건표 생성 자체를 막으면 안 됨). 2026-08-27 추가.

    status: '확정'(사람이 만든 xlsx) | '검토필요'(OCR 등 기계가 읽은 값).
    '검토필요'는 저장만 되고 fetch_all_specs()로는 안 나온다. 2026-09-02 추가."""
    if not specs:
        return False
    body = {"specs": specs, "source_file": source_file, "user_name": user_name,
            "status": status}
    result = _post('/spec_upload', body)
    return bool(result and result.get('ok'))


def fetch_all_specs() -> dict | None:
    """서버에 누적된 사양표 전체를 가져온다. 이번 실행에 사양표 파일을
    직접 지정하지 않았을 때 대체용으로 쓴다. 서버가 없거나/실패하거나/
    아직 하나도 안 쌓였으면 None(사양 검증 없이 진행하던 기존 동작
    그대로 - 즉, 이 기능이 있다고 없던 사양 검증을 억지로 만들어내지
    않는다). 2026-08-27 추가."""
    result = _post('/spec_all', {})
    if result is None:
        return None
    specs = result.get('specs')
    return specs if specs else None


def log_result(pairs, current=None, time_cy=None, force=None, source='실측',
                user_name=None, drawing=None) -> bool:
    """확정된 결과 하나를 서버에 기록해 데이터가 쌓이게 한다.
    실패해도 예외 없이 False만 돌려준다 - 호출부는 무시해도 된다."""
    panels = [{"material": m, "thickness": t} for m, t in pairs]
    body = {
        "panels": panels, "current": current, "time_cy": time_cy, "force": force,
        "source": source, "user_name": user_name, "drawing": drawing,
    }
    result = _post('/log', body)
    return result is not None


# ── GUI "업로드" 탭 전용 (2026-09-07) ─────────────────────────────────
# gui/app.py의 Api.check_health/diagnose_upload/commit_upload가 그대로
# 호출한다. server/app.py의 /health, /upload/diagnose, /upload/commit과
# 한 쌍이다.

def check_health() -> dict | None:
    """서버가 켜져 있는지 확인한다(업로드 탭의 "새로고침" 버튼 + 탭
    진입 시 자동 호출). predict/log_result가 쓰는 _unreachable
    회로차단과는 별개로 매번 새로 접속을 시도한다 - 사용자가 새로고침을
    누른다는 건 서버를 방금 켰을 수도 있다는 뜻이라, 예전에 안
    됐었다고 계속 SKIP하면 서버를 켜도 GUI가 영영 "연결 안됨"에서 못
    벗어난다. 성공하면 회로차단도 같이 풀어줘서 predict/log_result도
    다시 정상 동작하게 한다."""
    global _unreachable
    cfg = _load_config()
    if not cfg.get('enabled', True):
        _debug_log("SKIP(enabled=false) /health")
        return None
    url = cfg.get('server_url', _DEFAULT_CONFIG['server_url']).rstrip('/') + '/health'
    timeout = cfg.get('timeout_sec', _DEFAULT_CONFIG['timeout_sec'])
    req = urllib.request.Request(url, method='GET')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode('utf-8')
            _debug_log(f"OK {url} -> {body[:300]}")
            _unreachable = False
            return json.loads(body)
    except urllib.error.HTTPError as e:
        _debug_log(f"HTTPError {url} code={e.code} reason={e.reason}")
        return None
    except (urllib.error.URLError, OSError) as e:
        _unreachable = True
        _debug_log(f"URLError/OSError {url} type={type(e).__name__} err={e}")
        return None
    except Exception as e:
        _debug_log(f"기타예외 {url} type={type(e).__name__} err={e}")
        return None


def diagnose_upload(file_path: str) -> dict | None:
    """과거 조건표 엑셀을 서버에 올려 진단만 받는다(DB는 안 건드림).
    서버의 diag dict를 그대로 돌려준다(ok:True/False 포함) - 서버 자체에
    연결이 안 될 때만 None(호출부인 gui/app.py -> app.js가 "서버에
    연결할 수 없습니다"로 표시)."""
    return _post_multipart_file('/upload/diagnose', file_path)


def commit_upload(token: str, drawing: str, user_name: str | None = None,
                   replace: bool = False) -> dict | None:
    """diagnose_upload()로 받은 token을 확정해서 실제로 DB에 넣는다.
    실패(만료된 토큰 등)해도 서버가 응답만 했다면 {"ok": False,
    "error": ...}를 그대로 돌려준다 - 연결 자체가 안 될 때만 None."""
    body = {"token": token, "drawing": drawing, "user_name": user_name,
            "replace": bool(replace)}
    return _post_json_keep_error_body('/upload/commit', body, min_timeout=15)
