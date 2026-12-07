# -*- coding: utf-8 -*-
"""재시딩 전 사전 점검. 아무것도 쓰지 않는다(읽기 전용).

2026-08-31 신규. 만든 이유: 오늘 코드 8개를 고쳤는데 전부 클라우드/스크래치에서만
검증했다. 특히 ml.py의 강도 피처는 다른 scikit-learn 버전에서 검증한 것이라
운영 PC에서 /retrain이 500으로 죽을 위험이 있다(2026-08-25에 실제로 겪은 문제 -
"모델 파일은 항상 그 환경에서 직접 학습해야 함").

재시딩은 되돌리기 번거로우니, 그 전에 여기서 다 걸러낸다.

    python preflight.py --source "C:\\Users\\KDT58\\Desktop\\기업프로젝트 실 자료\\용접조건표_통합"
"""
from __future__ import annotations
import argparse, os, sys, glob, traceback

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'condition_engine'))

OK, WARN, BAD = "  ✅", "  ⚠️ ", "  ❌"
fails = []


def check(label, fn, fatal=True):
    try:
        msg = fn()
        print(f"{OK} {label}: {msg}")
        return True
    except Exception as e:
        print(f"{BAD if fatal else WARN} {label}: {type(e).__name__}: {e}")
        if fatal:
            fails.append(label)
            traceback.print_exc(limit=2)
        return False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    a = ap.parse_args()

    print("=" * 66)
    print("■ 재시딩 사전 점검 (읽기 전용 - 아무것도 안 씁니다)")
    print("=" * 66)

    print("\n[1] 실행 환경")
    check("python", lambda: sys.version.split()[0])
    def _sk():
        import sklearn, pandas, numpy, joblib
        return f"sklearn {sklearn.__version__} / pandas {pandas.__version__} / numpy {numpy.__version__} / joblib {joblib.__version__}"
    check("머신러닝 패키지", _sk)
    check("openpyxl", lambda: __import__("openpyxl").__version__)

    print("\n[2] 원본 조건표")
    def _src():
        if not os.path.isdir(a.source):
            raise FileNotFoundError(a.source)
        n = len([f for f in glob.glob(os.path.join(a.source, "*.xlsx"))
                 if not os.path.basename(f).startswith("~$")])
        return f"{a.source} (최상위 xlsx {n}개)"
    check("소스 폴더", _src)

    import reseed_all as R
    def _files():
        miss = [f for f in R.CORE_FILES if not os.path.exists(os.path.join(a.source, f))]
        if miss:
            raise FileNotFoundError(f"{len(miss)}개 없음: {miss[:2]}")
        return f"핵심 조건표 {len(R.CORE_FILES)}개 전부 있음"
    check("핵심 조건표 12개", _files)

    def _cn8():
        rel = R.find_cn8_xlsx(a.source)
        if rel:
            return f"원본 사용 - {rel}"
        csv = os.path.join(a.source, R.CN8_CSV)
        if os.path.exists(csv):
            raise RuntimeError("원본 엑셀 없음 → CSV 폴백(개별 판두께 없이 들어감)")
        raise FileNotFoundError("CN8 원본도 CSV도 없음")
    check("CN8", _cn8, fatal=False)

    def _nx5():
        miss = [f for f in R.NX5_FILES if not os.path.exists(os.path.join(a.source, f))]
        if miss:
            raise FileNotFoundError(f"{miss}")
        return f"NX5 {len(R.NX5_FILES)}개 있음"
    check("NX5", _nx5, fatal=False)

    print("\n[3] 서버 코드")
    import db
    check("db.py import", lambda: f"대상 {db.describe_target()}")

    def _conn_ok():
        # 2026-09-01 MariaDB 전환. 접속이 안 되면 서버가 아예 안 뜨므로 여기서 먼저 잡는다.
        c = db.get_conn(database=False)
        try:
            v = c.execute("SELECT VERSION() AS v").fetchone()["v"]
        finally:
            c.close()
        return f"접속 성공 - MariaDB {v}"
    check("MariaDB 접속", _conn_ok)

    def _cols():
        cfg = db.load_config()
        c = db.get_conn(database=False)
        try:
            exists = c.execute(
                "SELECT COUNT(*) AS n FROM INFORMATION_SCHEMA.SCHEMATA "
                "WHERE SCHEMA_NAME = ?", (cfg["database"],)).fetchone()["n"]
        finally:
            c.close()
        if not exists:
            return f"데이터베이스 '{cfg['database']}' 없음 - init_db()가 새로 만듭니다"
        c = db.get_conn()
        try:
            have = db._existing_columns(c, "records")
            if not have:
                return "records 테이블 없음 - init_db()가 새로 만듭니다"
            n = c.execute("SELECT COUNT(*) AS n FROM `records`").fetchone()["n"]
        finally:
            c.close()
        need = [x for x, _ in db._ADDED_COLUMNS if x not in have]
        if need:
            return f"현재 {n}건 / 컬럼 {len(have)}개 → 서버 재시작 시 {len(need)}개 추가 예정: {', '.join(need)}"
        return f"현재 {n}건 / 새 컬럼 이미 적용됨"
    check("records 테이블 상태", _cols)

    print("\n[4] 🔴 가장 위험한 부분 - 강도 피처가 이 환경에서 도는가")
    import ml
    check("ml.py import", lambda: f"타깃 {ml.TARGETS}")
    check("강도 파서", lambda: "SGAFC590→{} / SABC1470→{} / SPCC→{} / NONE→{}".format(
        ml._strength("SGAFC590"), ml._strength("SABC1470"), ml._strength("SPCC"), ml._strength("NONE")))
    check("타깃별 피처", lambda: " / ".join(f"{k}:{len(v)}개" for k, v in ml.NUM_BY_TARGET.items()))

    def _train():
        """가짜 데이터 60건으로 학습→저장→불러오기→예측까지. 운영 model.joblib은
        건드리지 않도록 MODEL_PATH를 임시 경로로 바꿔서 돌린다."""
        import tempfile, random
        real = ml.MODEL_PATH
        ml.MODEL_PATH = os.path.join(tempfile.mkdtemp(), "preflight.joblib")
        try:
            random.seed(0)
            mats = ["SGACUD", "SGAFC590", "SABC1470", "SPFC980Y", "SGARC340"]
            rows = []
            for i in range(60):
                m1, m2 = random.choice(mats), random.choice(mats)
                t1, t2 = random.choice([0.7, 1.0, 1.4, 1.6]), random.choice([0.7, 1.2, 2.0])
                rows.append(dict(mat1=m1, thk1=t1, mat2=m2, thk2=t2, mat3=None, thk3=None,
                                 mat4=None, thk4=None, panel_count=2, total_thk=t1 + t2,
                                 min_thk=min(t1, t2), current=8.0 + random.random(),
                                 time_cy=18 + random.random() * 6, force=220.0, source="실측"))
            r = ml.train(rows)
            if not r.get("trained"):
                raise RuntimeError(f"학습 실패: {r}")
            p = ml.predict(["SGAFC1470Y", "SGACUD", "NONE", "NONE"], 2, 2.4, 1.2, 1.2)
            if not p.get("predicted"):
                raise RuntimeError(f"예측 실패: {p}")
            return (f"학습 {r['n_rows']}건 → 저장 → 불러오기 → 처음 보는 재질 예측 OK "
                    f"(전류 {p['values']['current']}, 신뢰도 {p['confidence'].split('(')[0]})")
        finally:
            ml.MODEL_PATH = real
    check("학습→저장→예측 전체 왕복", _train)

    print("\n[5] 서버가 떠 있나 (떠 있으면 재시딩 전에 꺼야 함)")
    def _srv():
        import socket
        s = socket.socket(); s.settimeout(1)
        try:
            s.connect(("127.0.0.1", 5000)); return "5000 포트 응답 있음 → 재시딩 전에 서버를 꺼주세요"
        except Exception:
            return "서버 꺼져 있음 (재시딩하기 좋은 상태)"
        finally:
            s.close()
    check("Flask 서버", _srv, fatal=False)

    print("\n" + "=" * 66)
    if fails:
        print(f"❌ 치명적 문제 {len(fails)}건 - 재시딩하지 마세요: {', '.join(fails)}")
        sys.exit(1)
    print("✅ 사전 점검 통과. 재시딩 진행해도 됩니다.")
    print("\n다음 명령:")
    print(f'  python reseed_all.py --source "{a.source}"')
    print("  → 5,776건 나오면 정상")
    print("=" * 66)


if __name__ == "__main__":
    main()
