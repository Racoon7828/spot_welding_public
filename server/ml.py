# -*- coding: utf-8 -*-
"""용접조건 추천 모델 - 학습/저장/추론을 분리한다.

학습(train)은 무겁고 가끔(재학습 트리거 때)만 돈다. 추론(predict)은 가볍고
매 요청마다 돈다 - 그래서 이 둘을 분리해서, 학습된 모델을 파일(model.joblib)로
저장해두고 추론은 그 파일을 불러오기만 하면 되게 만든다. 데스크톱 앱은 서버에
HTTP로 물어보기만 하면 되므로 앱 쪽엔 scikit-learn을 번들할 필요가 없다.

강도(AHSS/CR 등)·도금 같은 "추정한" 카테고리는 쓰지 않는다(팀 원칙: 원본에
없는 값은 안 만든다) - 대신 재질 코드(mat1~mat4) 자체를 그대로 카테고리 피처로
쓴다. 판넬 순서는 물리적으로 무관하므로 db.py에서 이미 정렬해 슬롯에 넣어준다.
"""
from __future__ import annotations
import os
import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import (RandomForestRegressor, RandomForestClassifier,
                              ExtraTreesRegressor, ExtraTreesClassifier)
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.utils.class_weight import compute_sample_weight

import re

import joblib

MODEL_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "model.joblib")

# 2026-08-26 추가 - 재질명 표기 정규화 (condition_engine/matcher.py의
# material_key()와 완전히 같은 규칙을 그대로 옮겨왔다. usage.db의 mat1~4는
# 저장 경로에 따라 표기가 갈라져 있다: 과거 조건표 일괄 시딩분은 코팅스펙
# 없는 맨 코드(예: "SGACUD"), GUI 실사용 로깅분은 CATIA 추출 원본 그대로
# (코팅스펙 포함, 예: "SGACUD P60/P60")로 들어간다. 같은 재질인데 표기가
# 갈라지면 OneHotEncoder가 서로 다른 카테고리로 쪼개서 학습 데이터가
# 불필요하게 희석된다(실제로 12개 base 재질이 최대 5종류 표기로 쪼개져
# 있던 것을 usage.db 조회로 확인함). DB에 저장된 원본 값 자체는 안 건드리고,
# 학습/추론에 피처로 넣기 직전에만 정규화한다 - 원본 표기는 그대로 남아
# 감사(audit)에 계속 쓸 수 있다.
# 주의: server/는 desktop 앱(condition_engine/)과 분리 배포되는 구조라 그쪽을
# 직접 import하지 않고 로직만 복제했다 - matcher.py의 규칙이 바뀌면 여기도
# 같이 맞춰야 한다.
_ALT_RE = re.compile(r'\s*\(\s*ALT\b(?P<alt>[^)]*)\)', re.IGNORECASE)
_ALT_SUFFIX_RE = re.compile(r'\bALT\b\s*$', re.IGNORECASE)
# 2026-09-02 matcher.py와 동일하게 수정. 자세한 경위는 그쪽 주석 참고.
# 요지: 자릿수를 안 막아 'SABC1470 50/50'의 등급 1470까지 먹고 있었다
#       -> 'SABC'가 되어 _strength()가 1470MPa 강판을 270MPa 연강으로 봤다.
_COATING_SPEC_RE = re.compile(r'P?\d{2,3}\s*[/-]\s*P?\d{2,3}(?!\d)')
_COATING_GA_RE = re.compile(r'G-?A$', re.IGNORECASE)      # 끝에 오는 G-A/GA


def _material_key(material):
    """ML 피처용 재질 정규화 키. matcher.material_key()와 동일 규칙."""
    if not material:
        return material
    text = str(material)
    m = _ALT_RE.search(text)
    primary = (_ALT_RE.sub('', text).strip() if m else text.strip())
    if not primary:
        return primary
    primary = _ALT_SUFFIX_RE.sub('', primary)
    # 도금 스펙을 공백 제거 '전에' 뗀다 - 공백이 등급과 도금값의 경계 역할을
    # 한다. 순서를 바꾸면 등급까지 먹는다(matcher.material_key()와 동일).
    primary = _COATING_SPEC_RE.sub('', primary)
    primary = re.sub(r'\s+', '', primary).upper()
    primary = _COATING_GA_RE.sub('', primary)
    return primary

NUM_BASE = ["panel_count", "total_thk", "min_thk"]   # DB 컬럼에서 그대로 옴
# max_thk(가장 두꺼운 판) 추가 - min_thk(가장 얇은 판, 용접전류를 사실상 지배)만
# 쓰면 두께차가 큰 비대칭 조합(예: 0.7+0.7=1.4 vs 0.5+0.9=1.4)을 모델이 구분
# 못한다. thk1~thk4에서 계산해서 만든다(DB에 별도 컬럼 없음) - 2026-08-26 추가.
NUM = NUM_BASE + ["max_thk"]
CAT = ["mat1", "mat2", "mat3", "mat4"]
TARGETS = ["current", "time_cy", "force"]

# 실측값 표기 관례에 맞춘 반올림 자리수 (2026-09-07, 도경님 피드백).
# 2026-09-09 수정: time_cy를 정수(0자리)로 반올림하던 걸 뺐다. "시간도 절반
# 가까이 정수"라는 말만 보고 나머지 절반도 대충 반올림해도 된다고 잘못
# 판단했었다 - 실제로 세어보면 정수 49.4%, 소수 50.6%로 거의 반반이고,
# 소수 쪽은 노이즈가 아니라 0.2 CY 단위(14.4/18.6/19.2/24.6 등, 일부 설비가
# 이 단위로 통전시간을 설정함)로 뚜렷하게 규칙적이다. 정수로 뭉개면 이
# 설비들의 조건에 대해서는 매번 실제 설정값과 다른 값을 보여주는 셈이라,
# time_cy는 다른 항목처럼 기본값(2자리)을 쓰도록 바꿨다 - 0.2 단위든 4.98의
# 배수로 나오는 값(다펄스 관련으로 보이는 패턴, 인수인계서 §참고)이든 2자리면
# 원래 값을 그대로 보존하면서, 학습이 만들어내는 "27.341823CY" 같은 부동소수점
# 잡음만 정리된다.
# 전류(kA)는 여전히 대다수(89%)가 소수 1자리라 1로 두고, 가압력(kgf)은
# 99.8%가 정수라 0을 유지한다 - 이 둘은 위 문제에 해당하지 않는다.
TARGET_ROUND_DECIMALS = {"current": 1, "force": 0}

# ── 재질 강도 피처 (2026-08-31) ──────────────────────────────────────
_STRENGTH_RE = re.compile(r'(\d{3,4})')
MILD_STEEL_MPA = 270.0     # 숫자 없는 연강(SPCC/SGACUD/SGACC/SPCEN 등)


def _strength(mat):
    """재질명에서 인장강도(MPa)를 뽑는다. 보유 재질 111종 전부에서 파싱된다.
    SGAFC590 -> 590 / SABC1470 -> 1470 / SPCC -> 270(연강)"""
    if not mat or mat == "NONE":
        return None
    m = _STRENGTH_RE.search(str(mat))
    if m:
        v = int(m.group(1))
        if 270 <= v <= 2000:
            return float(v)
    return MILD_STEEL_MPA


def _is_coated(mat):
    """용융아연도금(SGA/SGC 계열) 여부. 아연층이 접촉저항을 바꾼다."""
    return 1.0 if str(mat or "").upper().startswith(("SGA", "SGC")) else 0.0


# 강도 관련 파생 피처. 전류·시간에만 쓰고 가압력에는 안 쓴다(위 독스트링 참고).
STR_FEATS = ["max_str", "min_str", "thk_ratio", "str_thk", "coated"]
# 2026-09-02 재측정. 재질 정규화 버그를 고치고 나서 다시 쟀다 - 전에는
# 'SABC1470 50/50'이 'SABC'가 되어 _strength()가 1470MPa 강판을 270MPa
# 연강으로 보고 있었다. 즉 강도 피처의 입력 자체가 틀려 있었다.
# 고친 뒤 차종 단위 분할로 재측정(ExtraTrees, 3통전 오염 제외):
#
#                두께만   두께+강도   차이
#   2통전 전류    88.1%    87.8%    -0.3%p
#   2통전 시간    91.2%    92.2%    +1.0%p   <- 여기만 도움된다
#   가압력       90.8%    89.7%    -1.1%p
#
# 그래서 강도 피처는 시간에만 쓴다. 전류는 예전에 넣어뒀던 것을 뺐다.
NUM_BY_TARGET = {
    "current": NUM,              # 강도 넣으면 -0.3%p
    "time_cy": NUM + STR_FEATS,  # 강도 넣으면 +1.0%p
    "force":   NUM,              # 강도 넣으면 -1.1%p
}

# ── 다펄스(83ms x N) 판별 (2026-09-03) ────────────────────────────────
#
# 원본 조건표의 2통전 시간 칸에 '83*4' 같은 표기가 있다 - 본열을 83ms씩 N번
# 끊어서 치라는 뜻이다. legacy_converter가 이걸 곱해서 415ms(=24.9CY) 한 값으로
# 저장했다. 즉 "끊어서 5번"이 "연속 415ms"가 되어 DB에 들어왔고, 모델은 그것을
# 연속 통전 시간으로 배웠다. 틀린 학습이다.
#
# ⚠️ 반드시 ms로 재야 한다. 20.0CY = 333.33ms인데 83x4 = 332ms라 1.3ms 차이다.
# 사이클 단위로 반올림해서 보면 20.0CY(단일통전, 316+123행)가 다펄스로 오탐된다.
# 실제 데이터에서 83의 정수배인 값은 정확히 6종뿐이고 잔차가 전부 0.0ms다:
#     14.94 / 19.92 / 24.90 / 29.88 / 34.86 / 39.84 CY  (= 83ms x 3,4,5,6,7,8)
# 가장 가까운 비(非)다펄스 값이 19.8CY(330ms, 잔차 2.0)와 20.0CY(잔차 1.3)이므로
# 허용폭 1.0ms면 양쪽이 깨끗하게 갈린다.
#
# k>=3 조건: 83x1, 83x2는 그냥 짧은 단일통전과 구분이 안 되고 실제로도 없다.
# cur3(3통전 값)이 있는 행은 시간과 무관하게 다펄스 취급한다 - NX5 SIDE에서
# 다펄스와 3통전이 항상 같이 나오기 때문이다.
MS_PER_CYCLE = 1000.0 / 60.0
PULSE_MS = 83.0             # ⚠️ 데이터에서 역산한 값. 설비 고정값인지 아진 확인 필요
PULSE_TOL_MS = 1.0
PULSE_MIN_REPEATS = 3

# 다펄스 행을 학습에서 뺄 타깃.
#
# 통전 스케줄이 다르면 전류·시간은 다른 물리다 - 섞어 학습시키면 안 된다.
# 반면 가압력은 용접건이 판을 누르는 기계적 클램핑 값이라 통전 스케줄과 무관하다.
# 실제로 차종 단위 교차검증(테스트셋을 단일통전 4,418행으로 고정한 공정 비교)에서
# 타깃마다 방향이 반대로 나왔다:
#
#                       현행 필터    ms 교정(다펄스 제외)
#   2통전 전류           94.8%   ->  95.5%   (+0.7%p)
#   2통전 시간           95.6%   ->  96.4%   (+0.8%p)
#   가압력               94.2%   ->  93.5%   (-0.7%p)  <- 빼면 오히려 나빠진다
#
# 그래서 가압력은 다펄스 행을 계속 쓴다. 타깃별로 다르게 거르는 이유가 이것이다.
PULSE_EXCLUDED_TARGETS = ("current", "time_cy")


def _missing(v):
    """None / NaN / 빈 문자열을 한 가지로 본다. pd.isna는 배열에도 반응하므로
    스칼라가 아닐 때는 그냥 '있음'으로 취급한다."""
    if v is None or v == "":
        return True
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def pulse_repeats(time_cy):
    """저장된 2통전 시간(CY)이 83ms의 몇 배인지. 다펄스가 아니면 None."""
    if _missing(time_cy):
        return None
    try:
        ms = float(time_cy) * MS_PER_CYCLE
    except (TypeError, ValueError):
        return None
    k = int(round(ms / PULSE_MS))
    if k >= PULSE_MIN_REPEATS and abs(ms - PULSE_MS * k) < PULSE_TOL_MS:
        return k
    return None


def is_pulsed(time_cy, cur3=None):
    """이 행이 다펄스(83ms x N) 조건인가.

    ⚠️ 이 함수가 다펄스 판별의 단일 출처다. db.py도 generate_report도 여기를
    쓴다. 규칙을 바꾸려면 반드시 전 행에 대해 before/after를 찍어보고 바꿀 것
    (matcher.py 재질 정규화 때 같은 실수를 했다 - 인수인계서 §6-①).

    ⚠️ cur3의 '없음'은 None으로만 오지 않는다. DataFrame에 담기는 순간 숫자
    컬럼의 None은 NaN이 되고, `NaN is not None`은 True다. 이걸 놓치면 전 행이
    다펄스로 판정된다(실제로 한 번 그렇게 났다). pd.isna로 검사해야 한다.
    """
    if not _missing(cur3):
        return True
    return pulse_repeats(time_cy) is not None


# ── 스퀴즈를 학습 타깃에서 뺀 이유 (2026-09-01, 넣었다가 되돌림) ──────
# 스퀴즈(가압력 도달시간)는 물리적으로 재질·두께가 아니라 용접건의 실린더/서보
# 특성과 설정 가압력이 정하는 값이다. 그런데도 재질·두께로 예측하는 분류기를
# 붙였고 GroupKFold(재질·두께 조합 단위) 정확일치 83.0%가 나와서 좋아 보였다.
# 누수였다 - usage.db의 스퀴즈는 파일 안에서 거의 상수라서:
#     CN8 QTR 862건 전부 3.0 / LX3 4개 파일 1,175건 전부 3.0
#     (7개 파일 중 5개가 고유값 1종, 변화가 있는 건 NX5 2개뿐)
# 재질조합으로 폴드를 갈라도 차종은 안 갈라지므로, 모델은 "이 재질조합은
# CN8이구나 -> CN8은 3.0"을 외운 것이다. 차종 단위로 갈라서(한 차종을 통째로
# 빼고 학습) 다시 재면:
#     ML 55.8%  <  "항상 3.0" 더미 63.3%
# 새 차종에서는 상수보다 못하다. 그런데 이 시스템의 용도가 바로 새 도면이다.
# 그래서 스퀴즈는 예측하지 않고 빈칸으로 둔다 - 1통전과 같은 이유다
# (우리 데이터가 그 변화를 설명하지 못한다). 다시 시도하려거든 반드시
# **차종 단위 분할**로 검증할 것. 조합 단위 분할은 이 데이터에서 못 믿는다.
CLS_TARGETS = []
THK_COLS = ["thk1", "thk2", "thk3", "thk4"]

MIN_TRAIN_ROWS = 10   # 이보다 적으면 학습 자체를 거부한다 (믿을 수 없는 모델을 만들지 않기 위함)

# source별 학습 가중치.
#
# 2026-09-01: 사실상 무의미해졌다. db.fetch_trainable()이 이제 source='실측'만
# 돌려주기 때문에 여기 오는 행은 전부 1.0이다. 그래도 남겨두는 이유는, 나중에
# 다른 출처를 학습에 넣기로 하면 그때 이 표만 고치면 되게 하기 위함이다.
#
# 전에는 '예측'(모델이 뱉은 값을 조건표 생성 때 자동 기록한 것)에 0.2를 줘서
# 조금만 반영했는데, 그 설계가 틀렸다 - 실무자가 결과 엑셀에서 값을 고쳐도
# 그 고친 값은 DB에 안 들어오고 모델의 원래 추측만 남는다. 가중치를 낮춰도
# 방향이 틀린 데이터를 먹이는 건 마찬가지라 아예 뺐다.
# 자세한 경위는 db.fetch_trainable() 독스트링에 있다.
SOURCE_WEIGHT = {"실측": 1.0}
DEFAULT_WEIGHT = 1.0   # fetch_trainable이 이미 걸러서 오므로 여기 오면 실측이다


def _prep(rows):
    df = pd.DataFrame(rows)
    for c in CAT:
        df[c] = df[c].fillna("NONE").astype(str).map(_material_key)
    for c in NUM_BASE:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in THK_COLS:
        if c not in df.columns:
            df[c] = np.nan
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["max_thk"] = df[THK_COLS].max(axis=1, skipna=True)
    # CN8 데이터처럼 개별 판 두께(thk1~4)를 일부러 안 채운 레코드는(총 두께/최소
    # 두께만 정확히 채우고, 판별 두께는 모르는 채로 정직하게 None으로 둔 경우 -
    # 위 "학습 데이터 현황" 참고) thk1~4가 전부 NaN이라 max(skipna=True)도
    # NaN이 된다. predict()가 max_thk 없을 때 min_thk로 대체하는 것과 똑같은
    # 규칙으로 여기서도 채워야 한다 - 안 그러면 RandomForest.fit()이
    # "Input X contains NaN"으로 죽는다(scikit-learn 버전에 따라 NaN을 알아서
    # 받아주는 버전도 있고 아닌 버전도 있어서, 실제 운영 PC(별도 sklearn 버전)
    # 에서만 재현됐었다 - 2026-08-26 발견·수정).
    df["max_thk"] = df["max_thk"].fillna(df["min_thk"])
    _add_strength_features(df)
    # 다펄스 여부. 학습 필터(타깃별)와 분류기 라벨 양쪽에서 쓴다.
    # cur3 컬럼이 없는 호출부(predict의 1행짜리 X 등)도 있으므로 없으면 None.
    cur3 = df["cur3"] if "cur3" in df.columns else pd.Series([None] * len(df), index=df.index)
    df["_pulsed"] = [is_pulsed(t, c) for t, c in zip(df.get("time_cy", pd.Series([None] * len(df))), cur3)]
    return df


def _add_strength_features(df):
    """재질명에서 강도 파생 피처를 만든다. train/predict 양쪽에서 같이 쓴다.
    RandomForest는 NaN을 못 받으므로 결측은 전부 채워 둔다."""
    s = pd.DataFrame({c: df[c].map(_strength) for c in CAT})
    df["max_str"] = s.max(axis=1, skipna=True).fillna(MILD_STEEL_MPA)
    df["min_str"] = s.min(axis=1, skipna=True).fillna(MILD_STEEL_MPA)
    ratio = df["max_thk"] / df["min_thk"].replace(0, np.nan)
    df["thk_ratio"] = ratio.replace([np.inf, -np.inf], np.nan).fillna(1.0)
    df["str_thk"] = (df["max_str"] * df["total_thk"]).fillna(0.0)
    df["coated"] = pd.DataFrame({c: df[c].map(_is_coated) for c in CAT}).max(axis=1).fillna(0.0)
    return df


def _pipeline(num=None):
    num = NUM if num is None else num
    # 2026-09-02: RandomForest -> ExtraTrees.
    #
    # 이력: 2026-08-25에 5개 모델(KNN/RF/XGBoost/CatBoost/GradientBoosting)을
    # 비교해 RF를 골랐다. 그때는 2,431건에 '조합 단위' 교차검증이었다.
    # 데이터가 5,373건으로 늘고 채점을 '차종 단위'(한 차종을 통째로 빼고
    # 그 차종을 맞히기 - 새 도면이 실제 용도이므로)로 바꿔서 다시 비교했다:
    #
    #                전류      시간     가압력
    #   RandomForest 88.2%    90.3%    86.1%
    #   ExtraTrees   89.7%    92.1%    86.5%   <- 세 개 다 우세
    #   HistGradBoost 87.2%   92.0%    84.3%
    #   GradBoost    87.4%    93.6%    84.8%
    #   KNN(k=3)     81.4%    83.8%    85.3%
    #
    # 4개 앙상블이 시간에서 94.1%로 더 높지만, 학습·추론이 4배 무거워지고
    # model.joblib도 4배 커진다. ExtraTrees 단독 92.1%와 2%p 차이라 안 쓴다.
    #
    # OneHotEncoder는 sparse_output=False - ExtraTrees는 희소행렬도 받지만
    # 나중에 HistGradientBoosting 같은 걸 시험할 때 바로 막히기 때문에
    # 처음부터 밀집으로 맞춰 둔다.
    pre = ColumnTransformer([
        ("n", StandardScaler(), num),
        ("c", OneHotEncoder(handle_unknown="ignore", sparse_output=False), CAT),
    ])
    return Pipeline([("pre", pre),
                     ("model", ExtraTreesRegressor(n_estimators=500, random_state=42,
                                                   n_jobs=-1))])


def _cls_pipeline(num=None):
    """분류용 파이프라인. 회귀와 전처리는 같고 모델만 분류기다.

    class_weight='balanced': 다펄스는 전체의 23.5%뿐이라 균등 학습시키면 모델이
    "전부 단일통전"이라고 답하는 쪽으로 쏠린다. 우리가 놓치면 안 되는 쪽은
    다펄스이므로(단일통전 값을 경고 없이 내놓는 게 제일 위험하다) 소수 클래스에
    가중치를 준다.
    """
    num = NUM if num is None else num
    pre = ColumnTransformer([
        ("n", StandardScaler(), num),
        ("c", OneHotEncoder(handle_unknown="ignore", sparse_output=False), CAT),
    ])
    return Pipeline([("pre", pre),
                     ("model", ExtraTreesClassifier(n_estimators=300, random_state=42,
                                                    n_jobs=-1, class_weight="balanced"))])


def _cls_fit(pipe, X, y, sample_weight=None):
    """_cls_pipeline()으로 만든 분류 파이프라인을 안전하게 학습시킨다.

    2026-09-08: class_weight="balanced"가 박힌 추정기에 sample_weight까지
    같이 넘기면, 희귀 클래스(예: 다펄스 반복횟수 N=8처럼 표본이 1~2건뿐인
    값)가 섞여 있을 때 sklearn이 내부적으로 클래스별 가중치를 다시
    계산하다가
        ValueError: The classes, [...], are not in class_weight
    를 던지는 사례가 실제로 재현됐다(POST /retrain 500 - pulse_n_model).
    sklearn 내부 검증 경로의 정확한 트리거 조건을 다 못 좁혀도, 애초에 그
    경로를 안 타게 우회하면 된다: balanced 가중치를 여기서 직접 계산해
    기존 sample_weight에 곱해 넣고, 추정기 쪽 class_weight는 꺼서(None)
    fit() 안에서의 재계산 자체를 건너뛴다. balanced 가중치와 sample_weight를
    곱해서 넘기는 것과 추정기가 class_weight="balanced" 단독으로 계산하는
    것은 수학적으로 같은 결과라, 다펄스 같은 소수 클래스를 놓치지 않는다는
    원래 의도(_cls_pipeline 주석 참고)는 그대로 유지된다.
    """
    if sample_weight is not None:
        combined = compute_sample_weight("balanced", y) * np.asarray(sample_weight)
        pipe.set_params(model__class_weight=None)
        pipe.fit(X, y, model__sample_weight=combined)
    else:
        pipe.fit(X, y)
    return pipe


# 다펄스 분류기가 쓰는 피처. 강도와 두께가 둘 다 필요하다 - 단순 규칙
# ("1470급이면 다펄스")은 정밀도 96.5%인데 재현율이 65%밖에 안 된다.
# 놓치는 353행이 "연강인데 두꺼운 것"(총두께 중앙 3.6mm, 3장 겹침)이라
# 강도만 봐도 안 되고 두께만 봐도 안 된다. 그래서 규칙 대신 분류기를 쓴다.
PULSE_CLS_NUM = NUM + STR_FEATS


def train_pulse_classifier(df, weights=None):
    """'이 조합은 다펄스로 쳐야 하는가' 분류기. 다펄스 행도 포함해 전 행으로 학습한다.

    차종 단위 교차검증(leave-one-차종-out, 15차종 5,776행):
        가중평균 정확도   98.0%
        더미('항상 단일')  76.5%     -> +21.5%p
        다펄스 있는 7개 차종 재현율  92.5 / 100 / 100 / 91.6 / 97.9 / 97.1 / 98.8 %
        다펄스 없는 8개 차종 오탐    98.6~100% 정확
    스퀴즈는 이 검증에서 더미한테 졌기 때문에(55.8% < 63.3%) 뺐다 - 이건 이겼다.
    ⚠️ 반복 횟수 N은 예측하지 않는다: 정확일치가 53.2%(NX5 SIDE는 24.8%)라
    현장에서 N=4(332ms)와 N=5(415ms)의 차이가 큰 것에 비해 못 믿을 수준이다.
    """
    y = df["_pulsed"].astype(bool)
    if y.nunique() < 2:
        return None
    pipe = _cls_pipeline(PULSE_CLS_NUM)
    cols = PULSE_CLS_NUM + CAT
    _cls_fit(pipe, df[cols], y.values, weights.values if weights is not None else None)
    pipe._num_cols = PULSE_CLS_NUM
    return pipe


def train(rows) -> dict:
    """rows: db.fetch_trainable()이 돌려준 dict 리스트.
    반환: {"trained": bool, "n_rows": int, "reason": str|None}"""
    if len(rows) < MIN_TRAIN_ROWS:
        return {"trained": False, "n_rows": len(rows),
                "reason": f"데이터가 {MIN_TRAIN_ROWS}건 미만입니다(현재 {len(rows)}건) - 재학습 보류"}

    df = _prep(rows)
    weights = df["source"].map(lambda s: SOURCE_WEIGHT.get(s, DEFAULT_WEIGHT)).astype(float) \
        if "source" in df.columns else pd.Series(1.0, index=df.index)
    pulsed = df["_pulsed"].astype(bool)
    models = {}
    n_by_target = {}
    for t in TARGETS:
        y = pd.to_numeric(df[t], errors="coerce")
        mask = y.notna()
        # 타깃별 다펄스 필터. 전류·시간만 뺀다(PULSE_EXCLUDED_TARGETS 주석 참고).
        if t in PULSE_EXCLUDED_TARGETS:
            mask = mask & ~pulsed
        if mask.sum() < MIN_TRAIN_ROWS:
            continue   # 가압력처럼 결측이 많은 타깃은 자료 모이기 전까진 건너뜀
        n_by_target[t] = int(mask.sum())
        num = NUM_BY_TARGET.get(t, NUM)
        if t in CLS_TARGETS:
            pipe = _cls_pipeline(num)
            _cls_fit(pipe, df.loc[mask, num + CAT], [str(v) for v in y[mask].values],
                     weights[mask].values)
            pipe._is_classifier = True
        else:
            pipe = _pipeline(num)
            pipe.fit(df.loc[mask, num + CAT], y[mask].values,
                     model__sample_weight=weights[mask].values)
        pipe._num_cols = num          # predict()가 같은 열 순서를 쓰도록 남겨둔다
        models[t] = pipe

    if not models:
        return {"trained": False, "n_rows": len(rows), "reason": "학습 가능한 타깃이 없습니다"}

    # 다펄스 분류기. 회귀 타깃과 달리 다펄스 행을 빼지 않고 전 행으로 학습한다
    # (다펄스가 뭔지 배워야 하므로).
    pulse_clf = train_pulse_classifier(df, weights)

    # ── 다펄스 전용 값 예측 (2026-09-07 추가) ────────────────────────────
    # 기존엔 다펄스로 판정되면 current/time_cy를 아예 안 줬다 - 단일통전
    # 행으로만 학습된 값이라 이 조합엔 처음부터 못 쓰는 값(다른 물리)이었기
    # 때문이다(PULSE_EXCLUDED_TARGETS 주석 참고). 그런데 도경님이 "그럼
    # 다펄스는 아예 예측을 못 하는 거냐"고 물어서 실제로 확인해봤다.
    #
    # 확인 결과: 다펄스 행의 'current'(버스트 중 실제로 흘리는 전류) 자체는
    # 단일통전 전류와 같은 물리량·같은 스케일이다(실측 7.7~10.2kA) - 그냥
    # 처음부터 다펄스 행만 따로 모아 학습하면 됐다. 차종 단위
    # leave-one-out 검증: MAE 0.567 (더미=항상 평균 대비 0.809) - 유의미한
    # 개선.
    #
    # 반면 반복횟수(N, 83ms를 몇 번 반복하는지)는 여전히 못 미덥다 -
    # 정확일치(top-1) 57.5%로 더미(50.7%)와 큰 차이가 없다. 대신 상위 2개
    # 후보 안에 정답이 있는 비율은 80.2% - 그래서 "확답 하나"가 아니라
    # "유력 후보 몇 개 + 확률"로 보여주는 쪽을 택했다(등급·확답을 우리가
    # 대신 정하지 않는다는 §10 이후의 방향과 같은 원칙).
    #
    # cur3(3통전) 값은 이번에 같이 검토했지만 만들지 않았다 - 실측
    # 639건이 전부 NX5 SIDE **한 차종**에서만 나온 데이터라, 다른 재질
    # 조합 학습검증(GroupKFold)으로 봐도 더미 대비 개선폭이 미미하고
    # (MAE 0.248 vs 더미 0.278), 결정적으로 **차종 단위 교차검증 자체가
    # 불가능**하다 - 새 차종에서도 통할지 확인할 방법이 없다. 이 코드베이스
    # 원칙("차종 단위로 갈라서 다시 재지 않은 조합 단위 검증은 못 믿는다" -
    # 스퀴즈 §9-1과 같은 교훈)에 따라 지금은 만들지 않는다. 다른 차종에서도
    # 3통전 사례가 쌓이면 재검토.
    pulse_rows = df[pulsed].copy()
    weights_pulse = weights.loc[pulse_rows.index]
    pulse_current_model = None
    pulse_n_model = None
    if len(pulse_rows) >= MIN_TRAIN_ROWS:
        cur_y = pd.to_numeric(pulse_rows["current"], errors="coerce")
        cur_mask = cur_y.notna()
        if cur_mask.sum() >= MIN_TRAIN_ROWS:
            pulse_current_model = _pipeline(NUM)
            pulse_current_model.fit(pulse_rows.loc[cur_mask, NUM + CAT], cur_y[cur_mask].values,
                                     model__sample_weight=weights_pulse[cur_mask].values)
            pulse_current_model._num_cols = NUM

        n_vals = pulse_rows["time_cy"].map(pulse_repeats)
        n_mask = n_vals.notna()
        if n_mask.sum() >= MIN_TRAIN_ROWS and n_vals[n_mask].nunique() >= 2:
            pulse_n_model = _cls_pipeline(NUM)
            _cls_fit(pulse_n_model, pulse_rows.loc[n_mask, NUM + CAT],
                     n_vals[n_mask].astype(int).astype(str).values,
                     weights_pulse[n_mask].values)
            pulse_n_model._num_cols = NUM

    # 재질조합(mat1~mat4)별 학습 데이터 개수 - predict()에서 "이 조합 몇 건 배웠는지"
    # (n_similar)로 돌려줘서, 처음 보는 조합에 대한 외삽인지 담당자가 판단할 수 있게
    # 한다. 2026-08-26 추가.
    combo_counts = {k: int(v) for k, v in df.groupby(CAT).size().to_dict().items()}

    # 재질조합 + 두께조합별 학습 데이터 개수 (2026-09-04 추가).
    #
    # 문제: combo_counts는 두께를 아예 안 본다(주석에도 "두께 무관"이라고 써
    # 있었다). 그래서 흔한 재질조합(예: SGARC440+SGARC440)이 1.4/1.4mm로는
    # 수백 번 학습됐어도, 그 조합이 2.6/2.8mm처럼 학습 데이터에 아예 없는
    # 두께로 들어오면 - 재질조합 기준으로는 여전히 "학습 많음"이라 confidence가
    # "높음"으로 뜬다. 실제로는 이 두께에 대해서는 완전히 처음 보는 외삽인데도
    # 담당자는 "높음"만 보고 그대로 쓸 위험이 있다(도경님 지적, §대화 2026-09-04).
    #
    # 그래서 두께를 포함한 별도 카운트를 하나 더 만든다. 묶는 키로 thk1~4
    # 대신 min_thk/max_thk/total_thk를 쓰는 이유: CN8 데이터처럼 개별 판
    # 두께(thk1~4)를 일부러 안 채운 레코드가 있다(_prep 주석 참고) - thk1~4로
    # 묶으면 그 행들이 전부 카운트에서 빠져 실제보다 더 "처음 보는 두께"로
    # 보인다. min/max/total_thk는 항상 채워진다(_prep에서 max_thk를 min_thk로
    # 폴백해두므로).
    #
    # ⚠️ 한계: 3장 이상 겹치는 조합은 min/max/total만으로 각 판 두께 조합을
    # 완전히 구분 못한다(예: 1.0+0.9+0.9=2.8과 다른 배치의 2.8이 섞일 수
    # 있음). 그래도 두께를 아예 무시하는 것보다는 훨씬 낫고, 실무에서 가장
    # 흔한 2장 겹침에서는 min/max가 곧 그 두 판의 실제 두께라 정확하다.
    _thk_key_df = df.assign(
        _min_r=df["min_thk"].round(2),
        _max_r=df["max_thk"].round(2),
        _tot_r=df["total_thk"].round(2),
    )
    thk_combo_counts = {
        k: int(v) for k, v in
        _thk_key_df.groupby(CAT + ["_min_r", "_max_r", "_tot_r"]).size().to_dict().items()
    }

    # 재질조합별 실측 근거 예시 (2026-09-04 추가).
    #
    # "신뢰도 보통/높음"처럼 우리가 등급을 매겨서 대신 판단해주는 대신 -
    # 그건 우리 몫이 아니라는 게 도경님 판단(§대화 2026-09-04) - ML예측이
    # 실제로 어떤 DB 기록에 기대고 있는지를 그대로 보여준다. predict()가
    # 이 조합의 실측 기록 중 쿼리 두께와 가장 가까운 몇 건을 찾아 담당자에게
    # 보여줄 수 있도록, 조합별로 두께-값 쌍을 남겨둔다.
    #
    # 같은 두께가 수십 번 반복되는 조합이 많아서(예: 흔한 조합은 같은
    # 0.65/0.7mm이 수백 건) 전부 남기면 근거 목록이 중복으로 도배된다 - 두께
    # 조합(반올림 2자리)별로 1건만 남긴다. 여러 건이 겹치면 groupby가 만나는
    # 순서상 마지막 값(대개 더 최근에 들어온 값)이 남는다 - 근거로는 대표
    # 1건이면 충분하고, 어차피 같은 조합·두께는 실측값도 거의 동일하다.
    EXAMPLE_COLS = ["drawing", "min_thk", "max_thk", "total_thk",
                    "current", "time_cy", "force", "created_at"]

    def _clean(v):
        try:
            if v is None or pd.isna(v):
                return None
        except (TypeError, ValueError):
            pass
        if isinstance(v, np.floating):
            return float(v)
        if isinstance(v, np.integer):
            return int(v)
        return v

    combo_examples = {}
    for combo, sub in df.groupby(CAT):
        dedup = {}
        for _, row in sub.iterrows():
            key = (round(float(row["min_thk"]), 2), round(float(row["max_thk"]), 2))
            dedup[key] = row
        combo_examples[combo] = [
            {c: _clean(row.get(c)) for c in EXAMPLE_COLS} for row in dedup.values()
        ]

    # 원자적 저장 (2026-09-03 코드리뷰 대응). app.py가 threaded=True로 바뀌면서
    # /retrain이 도는 동안에도 /predict가 동시에 들어와 load()가 실행될 수
    # 있다. joblib.dump(..., MODEL_PATH)로 바로 쓰면 그 사이에 파일이 반쯤만
    # 써진 상태를 읽어 load()가 깨진 pickle로 죽을 수 있다 - 같은 폴더에
    # 임시파일로 다 쓴 다음 os.replace()로 한 번에 갈아치운다. os.replace는
    # 같은 파일시스템 안에서 원자적이라(POSIX rename, Windows도 동일 보장)
    # 그 순간 load()가 오든 옛 파일 전체 아니면 새 파일 전체만 보인다 -
    # 중간 상태는 절대 안 보인다.
    tmp_path = MODEL_PATH + f".tmp-{os.getpid()}"
    joblib.dump({"models": models, "n_rows": len(rows), "combo_counts": combo_counts,
                 "thk_combo_counts": thk_combo_counts, "combo_examples": combo_examples,
                 "pulse_clf": pulse_clf, "n_pulsed": int(pulsed.sum()),
                 "n_by_target": n_by_target,
                 "pulse_current_model": pulse_current_model,
                 "pulse_n_model": pulse_n_model}, tmp_path)
    os.replace(tmp_path, MODEL_PATH)
    # n_rows는 '받은 행 수'다. 타깃별로 실제 학습에 쓴 행 수는 n_by_target에
    # 따로 담는다 - 다펄스 필터가 타깃마다 다르게 걸리기 때문이다.
    return {"trained": True, "n_rows": len(rows), "targets": list(models.keys()),
            "n_pulsed": int(pulsed.sum()), "n_by_target": n_by_target,
            "pulse_classifier": pulse_clf is not None}


def load():
    if not os.path.exists(MODEL_PATH):
        return None
    return joblib.load(MODEL_PATH)


def predict(panels_slots, panel_count, total_thk, min_thk, max_thk=None):
    """panels_slots: [mat1, mat2, mat3, mat4] (없으면 'NONE'). max_thk를 안 넘기면
    (구버전 호출부 대비) min_thk로 대체한다 - 판이 1장뿐인 경우와 동일하게 처리.
    반환: {"predicted": bool, "values": {...}, "uncertainty": {...},
           "n_similar": int, "n_similar_thk": int|None, "confidence": str,
           "similar_examples": [{"drawing", "min_thk", "max_thk", "total_thk",
                                  "current", "time_cy", "force", "created_at"}, ...],
           "pulsed": bool, "pulse_confidence": float|None, "pulse_note": str,
           "pulse_hint": {"current": float, "n_candidates": [{"n": int, "prob": float}, ...]}}
    또는 학습된 모델이 없으면 predicted=False.

    pulse_hint (2026-09-07 추가): 다펄스로 판정된 경우에만 붙는다. 다펄스
    행만 따로 모아 학습한 별도 모델의 결과 - "current"는 버스트 전류의
    참고 예측값(단일통전 전류와 물리량은 같되, 다펄스 행으로만 학습해서
    다펄스 조합에 실제로 쓸 수 있음 - 차종 단위 검증 MAE 0.567, train()
    주석 참고), "n_candidates"는 반복횟수(N) 확답 대신 유력 후보 상위
    2개 + 확률(정확일치로는 못 미더워서 - top-1 57.5% - 후보로 보여주고
    최종 선택은 사람에게 맡긴다). 학습 데이터가 부족하거나(§train() 주석)
    구모델(이 필드 학습 전 model.joblib)이면 조용히 생략된다.

    similar_examples (2026-09-04 추가): 이 재질조합의 실측 기록 중 지금 두께와
    가장 가까운 순서로 최대 3건. "신뢰도 보통/높음" 같은 등급은 우리가 대신
    판단하는 것이라 - 실제로 어떤 DB 기록에 근거해 이 값이 나왔는지를 그대로
    보여주고 판단은 담당자에게 맡긴다(도경님 판단, §대화 2026-09-04).

    uncertainty: ExtraTrees는 트리 여러 개(n_estimators=500)의 평균으로 예측하므로,
    트리들이 서로 얼마나 다른 값을 내는지(표준편차)가 모델 스스로의 확신도를 보여준다 -
    새로 지어낸 지표가 아니라 모델 내부 상태를 그대로 드러낸 것.

    n_similar/n_similar_thk/confidence (2026-08-26 추가, 2026-09-04 두께 반영):
    n_similar은 이 재질조합(mat1~mat4, 두께 무관)을 학습 데이터에서 몇 번 봤는지.
    n_similar_thk는 같은 재질조합 **그리고** 같은 두께조합(min/max/total_thk 기준,
    train()의 thk_combo_counts 주석 참고)을 몇 번 봤는지 - 재질조합은 흔해도
    두께가 처음이면(예: 2.6/2.8mm) 이쪽은 0이 된다. confidence는 이제 두 값을
    같이 본다: 재질조합 자체가 없으면(n_similar==0) 가장 낮은 단계, 재질조합은
    있지만 이 두께조합이 없으면(n_similar_thk==0) 마찬가지로 낮은 단계(외삽
    경고), 그 외에는 두께조합 기준 빈도로 보통/높음을 가른다.
    n_similar_thk가 None이면 구모델(model.joblib이 이 변경 전에 학습된 경우) -
    두께 인덱스가 아직 없어 재질조합 기준(n_similar)으로만 보통/높음을
    가른다. 다음 /retrain부터 정상 반영된다.
    """
    bundle = load()
    if bundle is None:
        return {"predicted": False, "reason": "아직 학습된 모델이 없습니다"}

    if max_thk is None:
        max_thk = min_thk
    slots = [_material_key(panels_slots[0]) or "NONE", _material_key(panels_slots[1]) or "NONE",
             _material_key(panels_slots[2]) or "NONE", _material_key(panels_slots[3]) or "NONE"]
    row = {
        "panel_count": panel_count, "total_thk": total_thk, "min_thk": min_thk, "max_thk": max_thk,
        "mat1": slots[0], "mat2": slots[1], "mat3": slots[2], "mat4": slots[3],
    }
    X = pd.DataFrame([row])
    _add_strength_features(X)
    values = {}
    uncertainty = {}
    for t, pipe in bundle["models"].items():
        # 구모델(강도 피처 이전에 학습된 model.joblib)은 _num_cols가 없다 - NUM으로 폴백.
        num = getattr(pipe, "_num_cols", NUM)
        if getattr(pipe, "_is_classifier", False):
            # 분류 타깃: 라벨이 문자열이라 float으로 되돌린다. 불확실도는
            # 트리 산포 대신 "고른 클래스의 확률"을 쓴다 - 1.0이면 300그루가
            # 만장일치, 0.4면 갈렸다는 뜻이라 회귀의 표준편차와 같은 역할을 한다.
            label = pipe.predict(X[num + CAT])[0]
            values[t] = round(float(label), TARGET_ROUND_DECIMALS.get(t, 2))
            try:
                proba = pipe.predict_proba(X[num + CAT])[0]
                uncertainty[t] = round(float(proba.max()), 2)
            except Exception:
                uncertainty[t] = None
            continue
        values[t] = round(float(pipe.predict(X[num + CAT])[0]), TARGET_ROUND_DECIMALS.get(t, 2))
        try:
            Xt = pipe.named_steps["pre"].transform(X[num + CAT])
            forest = pipe.named_steps["model"]
            tree_preds = np.array([est.predict(Xt)[0] for est in forest.estimators_])
            uncertainty[t] = round(float(tree_preds.std()), 2)
        except Exception:
            uncertainty[t] = None

    combo_counts = bundle.get("combo_counts", {})
    n_similar = int(combo_counts.get(tuple(slots), 0))

    # 2026-09-04: 재질조합만으로는 두께 외삽을 못 잡는다(위 predict() 독스트링
    # 참고) - thk_combo_counts가 있으면 재질+두께 기준으로도 세서 같이 본다.
    thk_combo_counts = bundle.get("thk_combo_counts")
    if thk_combo_counts is None:
        n_similar_thk = None   # 구모델 - 두께 인덱스 없음
    else:
        thk_key = tuple(slots) + (round(min_thk, 2), round(max_thk, 2), round(total_thk, 2))
        n_similar_thk = int(thk_combo_counts.get(thk_key, 0))

    if n_similar == 0:
        confidence = "낮음(이 재질조합 학습 데이터 없음 - 다른 조합에서 추정)"
    elif n_similar_thk == 0:
        confidence = "낮음(이 재질조합은 학습됨 - 이 두께조합은 학습 데이터에 없음, 외삽)"
    elif n_similar_thk is None:
        # 구모델 - 두께 인덱스가 없어 예전 방식(재질조합 개수)으로만 판단.
        confidence = "보통" if n_similar < 5 else "높음"
    elif n_similar_thk < 5:
        confidence = "보통"
    else:
        confidence = "높음"

    # 근거 예시 (2026-09-04 추가). 등급을 매겨 대신 판단하는 대신, 이 조합의
    # 실측 기록 중 지금 두께와 가장 가까운 것부터 최대 3건을 그대로 보여준다
    # - train()의 combo_examples 주석 참고. 구모델(이 필드가 없는 model.joblib)
    # 이면 조용히 빈 목록을 준다.
    combo_examples = bundle.get("combo_examples", {})
    examples = combo_examples.get(tuple(slots), [])
    if examples:
        def _dist(e):
            d = 0.0
            d += abs((e.get("min_thk") or 0.0) - min_thk)
            d += abs((e.get("max_thk") or 0.0) - max_thk)
            return d
        similar_examples = sorted(examples, key=_dist)[:3]
    else:
        similar_examples = []

    out = {"predicted": True, "values": values, "uncertainty": uncertainty,
           "n_similar": n_similar, "n_similar_thk": n_similar_thk,
           "confidence": confidence, "trained_on": bundle["n_rows"],
           "similar_examples": similar_examples}

    # ── 다펄스 경고 ──────────────────────────────────────────────────
    # values["current"]/["time_cy"]는 **단일통전** 행으로만 학습된 값이다.
    # 이 조합이 다펄스로 쳐야 하는 조합이면 그 값은 애초에 틀린 종류의 답이다.
    # 틀린 걸 모르는 게 제일 위험하므로, 값을 내되 반드시 같이 알린다.
    # (구모델은 pulse_clf가 없다 - 다음 /retrain부터 반영된다.)
    clf = bundle.get("pulse_clf")
    if clf is not None:
        try:
            num = getattr(clf, "_num_cols", PULSE_CLS_NUM)
            pulsed = bool(clf.predict(X[num + CAT])[0])
            try:
                proba = float(clf.predict_proba(X[num + CAT])[0].max())
            except Exception:
                proba = None
            out["pulsed"] = pulsed
            out["pulse_confidence"] = round(proba, 2) if proba is not None else None
            if pulsed:
                out["pulse_note"] = ("다펄스 조건 (83ms 반복) - 실무자 확인 필요. "
                                     "아래 2통전 전류/시간은 단일통전 기준 값입니다.")
                # ── 다펄스 전용 전류/반복횟수 후보 (2026-09-07 추가) ────────
                # train()의 pulse_current_model/pulse_n_model 주석 참고.
                # 반복횟수(N)는 확답이 아니라 후보(상위 2개)+확률로 준다 -
                # 정확일치로는 못 미덥지만(top-1 57.5%) 후보 2개 안에는
                # 80.2% 들어있어서, 사람이 그 중에서 고르게 하는 편이 낫다.
                pulse_hint = {}
                pc_model = bundle.get("pulse_current_model")
                if pc_model is not None:
                    try:
                        pc_num = getattr(pc_model, "_num_cols", NUM)
                        pulse_hint["current"] = round(float(pc_model.predict(X[pc_num + CAT])[0]),
                                                      TARGET_ROUND_DECIMALS["current"])
                    except Exception:
                        pass
                pn_model = bundle.get("pulse_n_model")
                if pn_model is not None:
                    try:
                        pn_num = getattr(pn_model, "_num_cols", NUM)
                        pn_proba = pn_model.predict_proba(X[pn_num + CAT])[0]
                        pn_classes = pn_model.named_steps["model"].classes_
                        order = np.argsort(-pn_proba)[:2]
                        pulse_hint["n_candidates"] = [
                            {"n": int(pn_classes[i]), "prob": round(float(pn_proba[i]), 2)}
                            for i in order
                        ]
                    except Exception:
                        pass
                if pulse_hint:
                    out["pulse_hint"] = pulse_hint
        except Exception:
            pass   # 분류기가 실패해도 회귀 예측은 그대로 나가야 한다
    return out
