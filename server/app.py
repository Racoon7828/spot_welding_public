# -*- coding: utf-8 -*-
"""용접조건 DB 서버 - 도경님 컴퓨터에서 돌리는 팀 공용 서버.

목적: GUI 앱이 실행될 때마다 그 결과가 여기에 자동으로 쌓이고(POST /log),
쌓인 데이터로 학습한 모델이 새 조합의 조건을 추천해준다(POST /predict).
재학습은 지금은 수동 트리거(POST /retrain)만 있다 - 이게 잘 도는 거 확인되면
다음 단계로 매일 밤 자동 재학습(스케줄러)을 붙인다.

실행:
    pip install -r requirements.txt
    python app.py
    (기본 0.0.0.0:5000 으로 열림 - 같은 네트워크의 팀원들이 접속 가능)

같은 네트워크의 팀원 PC에서 접속하려면 도경님 컴퓨터의 사설 IP가 필요하다.
Windows에서 `ipconfig` 쳐서 나오는 IPv4 주소(예: 192.168.0.12)를 팀원들에게
알려주면, 팀원들은 http://192.168.0.12:5000 으로 접속하면 된다.
"""
from __future__ import annotations
import threading
import time
import datetime
import os
import tempfile
import uuid
from flask import Flask, request, jsonify, Response, g

import db
import ml
import upload_service

# 야간 자동 재학습 - 서버 켜져 있는 동안 매일 새벽 2시에 그때까지 쌓인
# 데이터로 자동 재학습한다. 사람이 매번 /retrain을 손으로 호출할 필요 없게
# 하기 위함(실제로 요청받음). 서버 프로세스가 꺼지면 이 스케줄도 같이
# 꺼진다 - 그래서 서버를 계속 켜두는 게 전제(도경님 컴퓨터가 팀 서버 역할).
# daemon=True라 이 스레드 때문에 서버 종료가 막히는 일은 없다.
AUTO_RETRAIN_HOUR = 2   # 새벽 2시 - 필요하면 이 숫자만 바꾸면 됨


def _auto_retrain_loop():
    while True:
        now = datetime.datetime.now()
        target = now.replace(hour=AUTO_RETRAIN_HOUR, minute=0, second=0, microsecond=0)
        if target <= now:
            target += datetime.timedelta(days=1)
        time.sleep(max(1.0, (target - now).total_seconds()))
        try:
            rows = db.fetch_trainable()
            result = ml.train(rows)
            print(f"[자동재학습 {datetime.datetime.now().isoformat(timespec='seconds')}] {result}")
        except Exception as e:
            # 자동 재학습이 실패해도 서버 자체(예측/기록)는 계속 돌아야 한다.
            print(f"[자동재학습 실패 {datetime.datetime.now().isoformat(timespec='seconds')}] {e}")

app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False   # 한글 응답이 \uXXXX로 안 깨지고 그대로 보이게
db.init_db()


# ── 인증 (2026-09-03 도입 → 2026-09-07 사원번호 방식으로 교체) ──────────
# 원래는 팀원별 API 키(SHA-256 해시 검증, server/manage_keys.py로 발급)였다.
# 도경님이 발급·복사·붙여넣기 절차가 실무자에게 번거롭다고 판단해서, 이미
# 다들 아는 사원번호를 그대로 받는 방식으로 바꿨다(§대화 2026-09-07,
# claude/다펄스_필터_구현_20260903.md §6-5 참고).
#
# ⚠️ 이건 "검증"이 아니라 "식별"이다 - 사원번호는 비밀정보가 아니라서(명함 등
# 으로 쉽게 알 수 있음), 이 헤더가 있는지만 보고 통과시키면 사원번호를 아는
# 외부인도 그대로 통과된다. 원래 인증을 도입한 목적("같은 네트워크의 아무나
# 접근 차단")은 이 방식으로는 지켜지지 않는다 - 편의를 위해 그 보안 수준을
# 낮추기로 도경님이 명시적으로 합의한 트레이드오프다.
#
# 경과기간은 그대로 둔다 - 이번에도 배포 즉시 강제하면 아직 GUI가 새 팝업으로
# 안 바뀐 팀원의 요청이 그 순간부터 전부 끊긴다. AUTH_GRACE_UNTIL 전까지는
# 사원번호가 없어도 "경고만 하고 통과"시키고, 그 날짜부터 사원번호(아무 값이나)
# 자체는 있어야 통과시킨다 - 그래도 값을 검증하지는 않는다.
AUTH_GRACE_UNTIL = datetime.date(2026, 9, 14)

# 이 경로들은 유예기간이 끝난 뒤에도 사원번호 없이 항상 통과시킨다.
#   /health - 서버가 떠 있는지 확인하는 용도라, 그 확인 자체가 막히면 안 된다.
#   /       - 브라우저가 업로드 화면(html)을 처음 열 때는 JS가 실행되기 전이라
#             커스텀 헤더(X-Employee-No)를 붙일 수 없다. 여길 막으면 화면
#             자체가 안 뜬다 - 화면 안의 개별 fetch() 호출들은 각자 인증을
#             받는다(upload_page.html의 authFetch() 참고).
_AUTH_EXEMPT_PATHS = {"/health", "/"}


@app.before_request
def _authenticate():
    if request.path in _AUTH_EXEMPT_PATHS:
        return None

    employee_no = request.headers.get("X-Employee-No")
    if db.record_employee_access(employee_no):
        g.api_user = employee_no
        return None

    if datetime.date.today() < AUTH_GRACE_UNTIL:
        # 유예기간 - 아직 막지 않고 서버 콘솔에만 남긴다.
        print(f"[인증 경고] {request.remote_addr} {request.method} {request.path} "
              f"- 사원번호 없음 (유예기간 {AUTH_GRACE_UNTIL} 까지는 통과)")
        g.api_user = None
        return None

    return jsonify({
        "error": "사원번호가 필요합니다. X-Employee-No 헤더에 사원번호를 넣어 주세요.",
        "help": "GUI 헤더의 🔑 버튼(또는 업로드 화면의 '사원번호 설정')으로 넣을 수 있습니다.",
    }), 401


@app.get("/health")
def health():
    return jsonify({"status": "ok", "records": db.count_records()})


@app.post("/log")
def log_record():
    """GUI 앱이 결과 하나(타점 하나)를 저장할 때 호출.

    body 예:
    {
      "panels": [{"material": "SGACUD", "thickness": 0.8},
                 {"material": "SGACUD", "thickness": 0.8}],
      "current": 6.0, "time_cy": 290, "force": 200,
      "source": "실측", "user_name": "도경", "drawing": "71550-P9000.CATPart"
    }
    전류/시간/가압력은 몰라도(예: 매칭 실패해서 값이 없는 경우) 없이 보내도 된다 -
    그 경우 판넬조합만 기록되고 학습에는 안 쓰인다(current/time_cy 둘 다 있어야 학습에 씀).
    """
    body = request.get_json(force=True, silent=True) or {}
    panels = body.get("panels")
    if not panels or not isinstance(panels, list):
        return jsonify({"error": "panels(배열)가 필요합니다"}), 400
    try:
        rid = db.insert_record(
            panels=panels,
            current=body.get("current"),
            time_cy=body.get("time_cy"),
            force=body.get("force"),
            source=body.get("source", "실측"),
            user_name=body.get("user_name"),
            drawing=body.get("drawing"),
        )
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    return jsonify({"id": rid, "total_records": db.count_records()})


@app.post("/predict")
def predict_condition():
    """새 판넬조합의 조건 추천. body 예:
    {"panels": [{"material": "SGACUD", "thickness": 0.8},
                {"material": "SPFC590", "thickness": 1.2}]}
    """
    body = request.get_json(force=True, silent=True) or {}
    panels = body.get("panels")
    if not panels or not isinstance(panels, list) or len(panels) < 2:
        return jsonify({"error": "panels(2장 이상 배열)가 필요합니다"}), 400

    cleaned = sorted(
        ((str(p["material"]).strip(), round(float(p["thickness"]), 3))
         for p in panels if p.get("material") and p.get("thickness") is not None),
        key=lambda x: (x[0], x[1]),
    )
    if len(cleaned) < 2:
        return jsonify({"error": "유효한 판넬이 2장 미만입니다"}), 400
    if len(cleaned) > 4:
        return jsonify({"error": "판넬은 최대 4장까지만 지원합니다"}), 400

    slots = [m for m, _t in cleaned] + [None] * (4 - len(cleaned))
    total_thk = round(sum(t for _m, t in cleaned), 3)
    min_thk = min(t for _m, t in cleaned)
    max_thk = max(t for _m, t in cleaned)

    result = ml.predict(slots, len(cleaned), total_thk, min_thk, max_thk)
    return jsonify(result)


@app.post("/retrain")
def retrain():
    """수동 재학습 트리거. 나중엔 스케줄러가 자동으로 이걸 호출하게 바꾼다."""
    rows = db.fetch_trainable()
    result = ml.train(rows)
    return jsonify(result)


@app.get("/records/unconfirmed")
def list_unconfirmed():
    """사람 확인 대기 중인 예측(ML예측/유사조건) 기록 목록 - 담당자가 이걸 보고
    맞는 것만 골라 POST /confirm으로 '예측확정'(가중치 1.0)으로 승격시킨다.
    2026-08-26 추가. server/review_cli.py로 대화형으로 돌리는 걸 권장."""
    limit = min(int(request.args.get("limit", 50)), 200)
    rows = db.fetch_unconfirmed(limit=limit)
    return jsonify({"count": len(rows), "records": rows})


@app.post("/confirm")
def confirm():
    """확인된 예측 기록을 '예측확정'으로 승격. body 예: {"ids": [12, 13]}.
    2026-08-26 추가."""
    body = request.get_json(force=True, silent=True) or {}
    ids = body.get("ids")
    if not ids or not isinstance(ids, list):
        return jsonify({"error": "ids(배열)가 필요합니다"}), 400
    try:
        ids = [int(i) for i in ids]
    except (TypeError, ValueError):
        return jsonify({"error": "ids는 정수 배열이어야 합니다"}), 400
    confirmed = db.confirm_records(ids)
    skipped = [i for i in ids if i not in confirmed]
    return jsonify({"confirmed": confirmed, "skipped": skipped,
                    "total_records": db.count_records()})


@app.get("/records")
def list_records():
    """디버깅용 - 최근 기록 확인."""
    limit = min(int(request.args.get("limit", 20)), 200)
    rows = db.fetch_trainable()
    return jsonify({"total_trainable": len(rows), "sample": rows[:limit]})


@app.post("/spec_upload")
def spec_upload():
    """사양표(ASSY 구성표) 파싱 결과를 누적 저장. body 예:
    {"specs": {"99000AJIN000": {"65158P9000": 1, ...}, ...},
     "source_file": "사양표_REINF전용.xlsx", "user_name": "..."}
    GUI가 사양표 파일을 성공적으로 읽을 때 자동으로 호출한다
    (2026-08-27 추가 - 매번 다시 안 올려도 되게 누적하기 위함).

    status(선택): '확정'(기본) | '검토필요'. OCR처럼 기계가 읽은 값은
    '검토필요'로 넣어야 한다 - fetch_all_specs()가 안 집어간다.
    모르는 값이 오면 안전한 쪽('검토필요')으로 떨어뜨린다."""
    body = request.get_json(force=True, silent=True) or {}
    specs = body.get("specs")
    if not specs or not isinstance(specs, dict):
        return jsonify({"ok": False, "error": "specs(dict)가 필요합니다"}), 400
    status = body.get("status") or "확정"
    if status not in ("확정", "검토필요"):
        status = "검토필요"
    try:
        n = db.upsert_spec_entries(specs, source_file=body.get("source_file"),
                                    user_name=body.get("user_name"),
                                    status=status)
        return jsonify({"ok": True, "upserted": n, "status": status,
                        "total": db.count_spec_entries()})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.post("/spec_all")
def spec_all():
    """지금까지 누적된 사양표 전체를 돌려준다. GUI가 이번 실행에 사양표
    파일을 안 붙였을 때 이걸로 대체한다. GET이 더 자연스럽지만 GUI 쪽
    server_client.py가 POST 헬퍼만 갖고 있어 그대로 맞췄다(회로차단
    로직 재사용)."""
    return jsonify({"specs": db.fetch_all_specs(), "total": db.count_spec_entries()})


# ── 과거 조건표 웹 업로드 (2026-09-01) ──────────────────────────────
# 실무자가 DB를 직접 열지 않고 브라우저에서 엑셀을 끌어다 놓으면 되게 한다.
# 올리자마자 넣지 않고 진단부터 보여준다 - 단위 혼재(ms/CY), 전류·시간 열
# 뒤바뀜, 백업본 혼입을 실제로 겪었기 때문에 사람 눈을 한 번 거치게 한다.
#
# 올린 파일은 임시 폴더에 두고 토큰으로만 참조한다. 확인을 누르면 그때 넣고,
# 안 누르면 그대로 버려진다(서버를 껐다 켜면 임시 파일도 정리된다).
_PENDING = {}          # token -> {"path":..., "diag":..., "created_at":...}
_PENDING_DIR = os.path.join(tempfile.gettempdir(), "spot_welding_uploads")
os.makedirs(_PENDING_DIR, exist_ok=True)
MAX_UPLOAD_MB = 60
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024

# 진단만 하고 커밋 안 한 업로드가 서버 안 끄면 메모리+임시파일에 계속 남는
# 문제 (2026-09-03 코드리뷰 대응). 실무자가 "진단"을 눌러놓고 화면을 닫아
# 버리는 경우가 실제로 생길 수 있다 - 배경 스레드 없이, 다음 진단 요청이
# 들어올 때 지난 것들을 한 번 훑어서 지운다(lazy eviction - 서버에 스레드를
# 더 안 늘리는 게 목적. 어차피 업로드가 뜸한 서버라 요청 사이 텀이 길어도
# 문제 없다).
PENDING_TTL_SEC = 3600   # 1시간 안에 커밋 안 하면 자동 만료


def _evict_expired_pending():
    now = time.monotonic()
    expired = [t for t, e in _PENDING.items() if now - e["created_at"] > PENDING_TTL_SEC]
    for t in expired:
        entry = _PENDING.pop(t, None)
        if entry:
            try:
                os.remove(entry["path"])
            except OSError:
                pass


@app.get("/")
def upload_page():
    """실무자용 업로드 화면. 팀원은 http://<도경님PC IP>:5000 만 열면 된다."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "upload_page.html")
    with open(path, encoding="utf-8") as f:
        return Response(f.read(), mimetype="text/html; charset=utf-8")


@app.post("/upload/diagnose")
def upload_diagnose():
    """엑셀을 받아서 읽어보기만 한다. DB는 안 건드린다."""
    _evict_expired_pending()
    f = request.files.get("file")
    if f is None or not f.filename:
        return jsonify({"ok": False, "errors": ["파일이 없습니다."]}), 400
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify({"ok": False,
                        "errors": ["엑셀 파일(.xlsx)만 올릴 수 있습니다."]}), 400

    token = uuid.uuid4().hex
    path = os.path.join(_PENDING_DIR, token + ".xlsx")
    f.save(path)
    try:
        diag = upload_service.diagnose(path, original_filename=f.filename)
    except Exception as e:      # noqa: BLE001
        try:
            os.remove(path)
        except OSError:
            pass
        return jsonify({"ok": False,
                        "errors": [f"진단 중 오류: {type(e).__name__} {e}"]}), 500

    if diag.get("ok"):
        _PENDING[token] = {"path": path, "diag": diag, "created_at": time.monotonic()}
        diag["token"] = token
    else:
        try:
            os.remove(path)
        except OSError:
            pass
    return jsonify(diag)


@app.post("/upload/commit")
def upload_commit():
    """진단을 확인한 사용자가 '넣기'를 눌렀을 때 실제로 DB에 넣는다."""
    body = request.get_json(force=True, silent=True) or {}
    token = body.get("token")
    entry = _PENDING.get(token)
    if entry is None:
        return jsonify({"ok": False,
                        "error": "만료된 요청입니다. 파일을 다시 올려주세요."}), 400

    drawing = (body.get("drawing") or entry["diag"]["drawing"]).strip()[:160]
    if not drawing:
        return jsonify({"ok": False, "error": "차종·부위 이름을 입력하세요."}), 400

    try:
        result = upload_service.commit(
            entry["path"], drawing,
            uploaded_by=(body.get("user_name") or None),
            replace=bool(body.get("replace")),
            original_filename=entry["diag"]["filename"])
    except Exception as e:      # noqa: BLE001
        return jsonify({"ok": False, "error": f"{type(e).__name__} {e}"}), 500
    finally:
        _PENDING.pop(token, None)
        try:
            os.remove(entry["path"])
        except OSError:
            pass

    result["ok"] = True
    return jsonify(result)


@app.get("/upload/list")
def upload_list():
    """지금까지 올라간 조건표 목록."""
    return jsonify({"files": db.list_seeded_files(),
                    "total_records": db.count_records()})


@app.post("/upload/delete")
def upload_delete():
    """조건표 하나를 통째로 되돌린다(그 차종의 '실측' 행까지 같이 삭제)."""
    body = request.get_json(force=True, silent=True) or {}
    try:
        n, name = db.delete_seeded_file(int(body.get("id")))
    except (TypeError, ValueError):
        return jsonify({"ok": False, "error": "id가 필요합니다."}), 400
    if name is None:
        return jsonify({"ok": False, "error": "그런 항목이 없습니다."}), 404
    return jsonify({"ok": True, "deleted_records": n, "filename": name,
                    "total_records": db.count_records()})


if __name__ == "__main__":
    threading.Thread(target=_auto_retrain_loop, daemon=True).start()
    # threaded=True (2026-09-03 코드리뷰 대응) - 기본값(False)이면 Flask 개발
    # 서버가 요청을 한 번에 하나씩만 처리한다. /retrain은 ExtraTrees 500그루
    # x 3~4개 타깃을 학습하느라 수십 초가 걸리는데, 그동안 다른 팀원의
    # /predict·/log가 전부 줄서서 기다리게 된다(실제로 확인됨). 학습 자체가
    # numpy/sklearn 쪽이라 GIL을 많이 놓아주므로 스레드로 나눠도 안전하다.
    # 동시 쓰기는 여전히 걱정할 만하지만(model.joblib을 학습 중에 predict()가
    # 읽는 경우) 그건 ml.py의 원자적 저장(train() 참고)으로 따로 막는다.
    app.run(host="0.0.0.0", port=5000, debug=False, threaded=True)
