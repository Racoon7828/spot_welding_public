# -*- coding: utf-8 -*-
"""사양표 캡처 이미지 -> {사양품번: {부품품번: 수량}} 변환.

외부 API/인터넷을 전혀 사용하지 않는다.
OpenCV + PaddleOCR + Tesseract OCR을 로컬 PC에서 실행한다.

대상 표의 공통 구조
==================
- 위쪽: 사양(ASSY) 품번이 세로로 나열됨
- 아래쪽: I/NO | PART NO | PART NAME | Q'TY 표
- Q'TY 오른쪽 여러 열이 위쪽 사양품번과 연결됨
- 품번/수량이 실제로 필요한 핵심 정보이며 PART NAME은 읽지 않는다.

v5 고도화
=========
- 얇은 CAD 도면 폰트 대응
- 71120-EN060 계열 하이픈 품번 구조 정규화
- O/0, C/0, E/6 등 숫자 영역 혼동 보정
- QTY 셀의 테두리/연결선을 제외한 내부 ROI 판정
- PART NO에서 확인된 suffix family로 사양코드 후검증

지원 방향
=========
1) 선명한 캡처
2) 어느 정도 흐린 도면 캡처
3) 여러 캡처 이미지를 읽어 한 specs dict로 병합

중요한 안전 원칙
================
- OCR이 확실하지 않은 품번은 억지로 생성하지 않는다.
- QTY 셀을 못 읽었지만 셀 내부에 글자가 확실히 있으면 1로 보완할 수 있으나,
  warnings에 기록한다.
- 사양코드와 QTY 열 매핑은 일반적인 도면 형식
  "위쪽 사양코드가 위→아래로 나열되고, 연결선은 오른쪽→왼쪽 QTY열로 이어짐"
  을 사용하여 bottom-to-top 사양 순서 = left-to-right QTY열 순서로 매핑한다.
- 표마다 구조가 크게 다르면 warnings와 함께 실패시키며 잘못된 데이터를
  조용히 확정하지 않는다.

Windows Tesseract
=================
pip의 pytesseract만으로는 OCR 엔진이 설치되지 않는다.
Tesseract OCR 본체를 Windows에 설치해야 한다.

일반 설치 위치는 자동 탐색한다:
    C:\\Program Files\\Tesseract-OCR\\tesseract.exe
    C:\\Program Files (x86)\\Tesseract-OCR\\tesseract.exe

환경변수 TESSERACT_CMD로 직접 경로를 지정할 수도 있다.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import time
import winreg
import numpy as np
from dataclasses import dataclass, field
from typing import Dict, List, Tuple, Optional

# Windows 인증서 저장소의 ASN1 손상 오류 방지 패치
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

try:
    import cv2
except ImportError as e:
    raise RuntimeError(
        "OpenCV가 설치되어 있지 않습니다. "
        "pip install opencv-python"
    ) from e

try:
    import pytesseract
    from pytesseract import Output
except ImportError as e:
    raise RuntimeError(
        "pytesseract가 설치되어 있지 않습니다. "
        "pip install pytesseract"
    ) from e


# ---------------------------------------------------------------------------
# Optional PaddleOCR recognizer
# ---------------------------------------------------------------------------
# PART NO / SPEC 문자 인식은 PaddleOCR + Tesseract를 함께 사용한다.
# PaddleOCR가 없거나 초기화에 실패하면 기존 Tesseract-only 경로로 자동 fallback.
# QTY는 숫자 전용 OpenCV/Tesseract 경로를 유지한다.
try:
    from paddleocr import PaddleOCR
except Exception:
    PaddleOCR = None

_PADDLE_OCR_INSTANCE = None
_PADDLE_OCR_INIT_ERROR = None
_PADDLE_OCR_DISABLED = (
    os.environ.get('OCR_DISABLE_PADDLE', '').strip().lower()
    in {'1', 'true', 'yes', 'on'}
)


def _get_paddle_ocr():
    """PaddleOCR singleton. 3.x / 2.x 초기화 옵션을 순차 시도."""
    global _PADDLE_OCR_INSTANCE
    global _PADDLE_OCR_INIT_ERROR

    if _PADDLE_OCR_DISABLED or PaddleOCR is None:
        return None

    if _PADDLE_OCR_INSTANCE is not None:
        return _PADDLE_OCR_INSTANCE

    if _PADDLE_OCR_INIT_ERROR is not None:
        return None

    # enable_mkldnn=False를 먼저 시도한다. oneDNN(mkldnn)을 켠 기본값으로는
    # 이 PC(paddlepaddle 3.3.1)에서 추론이 통째로 실패했다:
    #   NotImplementedError: ConvertPirAttribute2RuntimeAttribute not support
    #   [pir::ArrayAttribute<pir::DoubleAttribute>] ... onednn
    # 그런데 아래 호출부가 예외를 전부 삼켜서(except Exception -> None)
    # 겉으로는 'paddle_available: True'인데 실제로는 매번 빈 결과만 나오는,
    # 조용히 죽은 하이브리드 상태였다(실측: paddle 호출 16번 전부 빈 결과,
    # 정확도/속도가 Tesseract 단독과 완전히 동일). oneDNN을 끄면 정상
    # 동작한다(품번 인식 신뢰도 0.89~0.96).
    attempts = [
        dict(
            lang='en',
            use_doc_orientation_classify=False,
            use_doc_unwarping=False,
            use_textline_orientation=False,
            enable_mkldnn=False,
        ),
        dict(
            lang='en',
            use_doc_orientation_classify=False,
            use_doc_unwarping=False,
            use_textline_orientation=False,
        ),
        dict(
            lang='en',
            use_angle_cls=False,
            show_log=False,
        ),
        dict(lang='en'),
    ]

    last_error = None

    # 실측: 단독 실행 시 4~7초인데, GUI에서 IGES 파싱+판넬 캡처를 다 끝낸
    # 뒤에는 몇 분씩 걸린다는 보고가 있었다(재현 안 됨 - 단순히 OCC/vtk를
    # 먼저 로드해두고 다시 재봐도 여전히 몇 초였다). 실제 GUI 실행에서
    # 정확히 몇 초 걸리는지 로그로 남겨서 원인을 좁힌다.
    _t0 = time.perf_counter()

    for kwargs in attempts:
        try:
            _PADDLE_OCR_INSTANCE = PaddleOCR(**kwargs)
            print(
                f'[PaddleOCR 초기화] {time.perf_counter() - _t0:.1f}초',
                file=sys.stderr,
            )
            return _PADDLE_OCR_INSTANCE
        except TypeError as e:
            last_error = e
            continue
        except Exception as e:
            last_error = e
            break

    _PADDLE_OCR_INIT_ERROR = last_error or RuntimeError(
        'PaddleOCR 초기화 실패'
    )
    return None


def _flatten_paddle_strings(obj, output):
    """PaddleOCR 버전별 반환값에서 (text, confidence) 후보 추출."""
    if obj is None:
        return

    if isinstance(obj, str):
        value = obj.strip()
        if value:
            output.append((value, None))
        return

    if isinstance(obj, dict):
        texts = (
            obj.get('rec_texts')
            or obj.get('texts')
            or obj.get('text')
        )
        scores = (
            obj.get('rec_scores')
            or obj.get('scores')
            or obj.get('score')
        )

        if isinstance(texts, (list, tuple)):
            for i, value in enumerate(texts):
                if not isinstance(value, str):
                    continue
                score = None
                if isinstance(scores, (list, tuple)) and i < len(scores):
                    try:
                        score = float(scores[i])
                    except Exception:
                        pass
                output.append((value.strip(), score))

        elif isinstance(texts, str):
            score = None
            try:
                if scores is not None and not isinstance(
                    scores, (list, tuple, dict)
                ):
                    score = float(scores)
            except Exception:
                pass
            output.append((texts.strip(), score))

        for key, value in obj.items():
            if key in {
                'rec_texts', 'texts', 'text',
                'rec_scores', 'scores', 'score',
            }:
                continue
            _flatten_paddle_strings(value, output)
        return

    if isinstance(obj, (list, tuple)):
        # PaddleOCR 2.x detection + recognition result
        if (
            len(obj) == 2
            and isinstance(obj[1], (list, tuple))
            and len(obj[1]) >= 1
            and isinstance(obj[1][0], str)
        ):
            score = None
            if len(obj[1]) >= 2:
                try:
                    score = float(obj[1][1])
                except Exception:
                    pass
            output.append((obj[1][0].strip(), score))
            return

        # recognition-only result
        if len(obj) >= 1 and isinstance(obj[0], str):
            score = None
            if len(obj) >= 2:
                try:
                    score = float(obj[1])
                except Exception:
                    pass
            output.append((obj[0].strip(), score))
            return

        for value in obj:
            _flatten_paddle_strings(value, output)
        return

    # PaddleOCR 3.x Result 객체 대응
    for attr in ('json', 'res', 'data'):
        try:
            value = getattr(obj, attr)
        except Exception:
            continue

        try:
            if callable(value):
                value = value()
        except Exception:
            continue

        _flatten_paddle_strings(value, output)


def _paddle_text_candidates(img):
    """crop 하나를 PaddleOCR로 읽어 [(text, confidence), ...] 반환."""
    engine = _get_paddle_ocr()

    if engine is None:
        return []

    if img is None or getattr(img, 'size', 0) == 0:
        return []

    # PaddleOCR는 3채널 이미지를 요구한다. 이 모듈은 셀 crop을 흑백(2D)으로
    # 넘기고 있었는데, 그러면 predict()가
    #   ValueError: not enough values to unpack (expected 3, got 2)
    # 로 죽고 호출부가 그걸 삼켜서 그냥 빈 결과가 됐다 - paddle 경로가
    # 한 번도 실제로 쓰인 적이 없었다.
    if getattr(img, 'ndim', 0) == 2:
        try:
            img = cv2.cvtColor(img, cv2.COLOR_GRAY2BGR)
        except Exception:
            return []

    raw_result = None

    # PaddleOCR 3.x
    if hasattr(engine, 'predict'):
        try:
            raw_result = engine.predict(input=img)
        except TypeError:
            try:
                raw_result = engine.predict(img)
            except Exception:
                raw_result = None
        except Exception:
            raw_result = None

    # PaddleOCR 2.x fallback
    if raw_result is None and hasattr(engine, 'ocr'):
        try:
            raw_result = engine.ocr(img, cls=False)
        except TypeError:
            try:
                raw_result = engine.ocr(img)
            except Exception:
                raw_result = None
        except Exception:
            raw_result = None

    values = []
    _flatten_paddle_strings(raw_result, values)

    best = {}

    for raw, confidence in values:
        raw = (raw or '').strip()
        if not raw:
            continue

        try:
            conf_value = (
                float(confidence)
                if confidence is not None
                else 0.50
            )
        except Exception:
            conf_value = 0.50

        if raw not in best or conf_value > best[raw]:
            best[raw] = conf_value

    return sorted(
        best.items(),
        key=lambda item: item[1],
        reverse=True,
    )


def get_ocr_backend_status():
    """GUI/디버그에서 hybrid OCR 상태 확인용."""
    paddle = _get_paddle_ocr()

    return {
        'paddle_available': paddle is not None,
        'paddle_imported': PaddleOCR is not None,
        'paddle_error': (
            str(_PADDLE_OCR_INIT_ERROR)
            if _PADDLE_OCR_INIT_ERROR is not None
            else ''
        ),
        'tesseract_available': check_tesseract()[0],
    }



# 품번은 회사/차종별 형식이 다양하므로 지나치게 좁게 제한하지 않는다.
# 숫자/영문으로 시작하고 숫자/영문/하이픈 조합 7자 이상.
OCR_ENGINE_VERSION = 'v10.0-paddle-tesseract-hybrid'

# pytesseract는 Tesseract를 별도 프로세스로 띄우고 끝날 때까지 그냥
# 기다린다 - timeout을 안 주면, 복잡한 표/큰 이미지에서 Tesseract 자체가
# 멈추거나 극단적으로 느려질 때 파이썬 쪽이 영원히 안 돌아온다(실제로
# 겪음 - 로그도 안 찍히고 그냥 무한 로딩처럼 보였음). 이 시간 안에 안
# 끝나면 RuntimeError를 던지게 해서, 최소한 "시간 초과"로 실패하고
# 사용자에게 알릴 수 있게 한다.
TESSERACT_TIMEOUT_SEC = 60

# OCR에서 흔한 잡음 제거용.
_KEEP_PART_CHARS_RE = re.compile(r'[^0-9A-Z\-]')


@dataclass
class OCRImageResult:
    image_path: str
    specs: Dict[str, Dict[str, int]] = field(default_factory=dict)
    spec_names: List[str] = field(default_factory=list)
    part_numbers: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    table_bbox: Optional[Tuple[int, int, int, int]] = None
    qty_columns: List[Tuple[int, int]] = field(default_factory=list)


class SpecImageReadError(RuntimeError):
    pass


def _configure_tesseract():
    """Tesseract 실행파일을 로컬 Windows PC에서 자동 탐색.

    탐색 순서:
      1. TESSERACT_CMD 환경변수
      2. PyInstaller로 빌드했으면 - 빌드에 같이 담은 번들 Tesseract
         (vendor/tesseract-ocr/, spot_welding.spec가 채워 넣음)
      3. PATH의 tesseract
      4. Program Files 기본 설치경로
      5. Registry 설치경로

    2번 덕분에 exe만 받은 사람은 Tesseract를 따로 설치/다운로드할 필요가
    없다 - GUI의 "Tesseract OCR 설치" 버튼은 소스에서 직접 돌리는 개발
    환경이나, 번들 없이 exe만 복사해온 특수한 경우를 위한 대비책으로 남긴다.
    """
    candidates = []

    explicit = os.environ.get('TESSERACT_CMD', '').strip()
    if explicit:
        candidates.append(explicit)

    if getattr(sys, 'frozen', False):
        candidates.append(os.path.join(sys._MEIPASS, 'tesseract-ocr', 'tesseract.exe'))

    path_hit = shutil.which('tesseract')
    if path_hit:
        candidates.append(path_hit)

    _repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    candidates.append(os.path.join(_repo_root, 'vendor', 'tesseract-ocr', 'tesseract.exe'))

    candidates.extend([
        r'C:\Program Files\Tesseract-OCR\tesseract.exe',
        r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
    ])

    registry_locations = (
        (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Tesseract-OCR'),
        (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\WOW6432Node\Tesseract-OCR'),
        (winreg.HKEY_CURRENT_USER, r'SOFTWARE\Tesseract-OCR'),
    )

    for hive, key_path in registry_locations:
        try:
            with winreg.OpenKey(hive, key_path) as key:
                for value_name in ('Path', 'InstallDir', ''):
                    try:
                        value, _ = winreg.QueryValueEx(key, value_name)
                    except OSError:
                        continue
                    if value:
                        candidates.append(
                            os.path.join(str(value), 'tesseract.exe')
                        )
        except OSError:
            continue

    seen = set()

    for path in candidates:
        if not path:
            continue

        path = os.path.abspath(path)
        key = path.lower()

        if key in seen:
            continue
        seen.add(key)

        if os.path.isfile(path):
            pytesseract.pytesseract.tesseract_cmd = path
            return path

    # 못 찾으면 pytesseract 기본값("tesseract") 유지.
    # check_tesseract()가 실제 실행 여부를 검증한다.
    return pytesseract.pytesseract.tesseract_cmd


def check_tesseract() -> Tuple[bool, str]:
    """(사용가능 여부, 설명)."""
    _configure_tesseract()
    try:
        version = str(pytesseract.get_tesseract_version())
        return True, version.splitlines()[0] if version else 'Tesseract'
    except Exception as e:
        return False, str(e)


def _clean_ocr_token(text: str) -> str:
    s = (text or '').upper().strip()
    s = s.replace('—', '-').replace('–', '-').replace('_', '-')
    s = re.sub(r'\s+', '', s)
    return _KEEP_PART_CHARS_RE.sub('', s)



def _numeric_options(ch: str):
    """숫자 위치에서 가능한 OCR 후보.

    확실한 문자는 원값 비용 0.
    CAD 폰트에서 실제로 관찰된 혼동은 대체 후보로만 남긴다.
    표 전체 패턴이 있을 때 대체 후보가 선택될 수 있다.
    """
    ch = (ch or '').upper()

    if ch.isdigit():
        options = [(ch, 0)]

        # 실제 CAD 샘플에서 관찰된 숫자끼리의 혼동.
        if ch == '3':
            options.append(('9', 3))
        elif ch == '9':
            options.append(('3', 5))
        elif ch == '2':
            options.append(('7', 4))
        elif ch == '7':
            options.append(('2', 5))

        return options

    mapping = {
        'O': [('0', 1)],
        'D': [('0', 2)],
        'Q': [('0', 2)],
        'C': [('0', 2)],
        'I': [('1', 1)],
        'L': [('1', 1)],
        'Z': [('2', 2)],
        # S는 5가 일반적이지만 이 CAD 폰트에서는 9로도 자주 오인식됨.
        'S': [('5', 1), ('9', 3)],
        'G': [('6', 2)],
        'E': [('6', 3)],
        'B': [('8', 2)],
        'A': [('4', 2)],
    }

    return mapping.get(ch, [])


def _convert_numeric_exact(raw: str):
    """같은 길이의 문자열을 숫자블록으로 변환."""
    result = []
    cost = 0

    for ch in raw:
        opts = _numeric_options(ch)

        if not opts:
            return '', 999

        digit, c = min(
            opts,
            key=lambda x: x[1],
        )
        result.append(digit)
        cost += c

    return ''.join(result), cost


def _numeric_subsequences(raw: str, target_len: int):
    """OCR 문자열에서 숫자 후보들을 만든다.

    문자 하나가 여러 숫자로 보일 수 있으면 모두 후보로 유지한다.
    """
    from itertools import combinations, product

    raw = re.sub(
        r'[^0-9A-Z]',
        '',
        (raw or '').upper(),
    )

    if len(raw) < target_len:
        return []

    if len(raw) > target_len + 4:
        raw = raw[:target_len + 4]

    found = {}

    for combo in combinations(
        range(len(raw)),
        target_len,
    ):
        selected = [
            raw[i]
            for i in combo
        ]

        option_lists = [
            _numeric_options(ch)
            for ch in selected
        ]

        if any(
            not options
            for options in option_lists
        ):
            continue

        for option_combo in product(
            *option_lists
        ):
            value = ''.join(
                digit
                for digit, cost in option_combo
            )
            char_cost = sum(
                cost
                for digit, cost in option_combo
            )

            dropped = (
                len(raw)
                - target_len
            )

            gaps = sum(
                1
                for a, b in zip(
                    combo,
                    combo[1:],
                )
                if b != a + 1
            )

            edge_drop = (
                combo[0]
                + (
                    len(raw)
                    - 1
                    - combo[-1]
                )
            )

            score = (
                char_cost
                + dropped * 2
                + gaps
                + edge_drop
            )

            if (
                value not in found
                or score < found[value]
            ):
                found[value] = score

    return sorted(
        found.items(),
        key=lambda x: x[1],
    )


def _parse_hyphen_candidates(raw: str):
    """하이픈형 품번 후보 생성.

    길이를 특정 샘플에 고정하지 않는다.

    예:
        71120-EN060
        71550-P9000
        71560-P9150
    """
    s = _clean_ocr_token(
        raw
    ).strip('-')

    if '-' not in s:
        return []

    left_raw, right_raw = s.split(
        '-',
        1,
    )

    left_raw = re.sub(
        r'[^0-9A-Z]',
        '',
        left_raw,
    )
    right_raw = re.sub(
        r'[^0-9A-Z]',
        '',
        right_raw,
    )

    left_candidates = _numeric_subsequences(
        left_raw,
        5,
    )

    # left(대시 앞)가 항상 순수 숫자 5자리라고 가정하면 안 된다 - 실제로
    # '841C7-EK000', '841D7-EK000'처럼 숫자 사이에 영문 한 글자가 낀
    # 진짜 유효한 품번 형식이 있다(64200EK000 사양표에서 확인). 이런
    # 경우 _numeric_subsequences가 그 글자를 억지로 숫자로 치환해서
    # '84107'/'84102' 같은 완전히 다른 값을 만들어냈다 - Tesseract도
    # PaddleOCR(신뢰도 0.95~0.98)도 원문은 이미 정확히 읽고 있었는데
    # 이 단계에서 망가진 것. left_raw를 고치지 않은 원문 그대로도 후보에
    # 넣어서(비용 0 - 가장 저렴), 진짜 원문이 이겨야 할 자리에서 이길 수
    # 있게 한다. 숫자만 있는 표에서는 이 후보가 그냥 기존 순수숫자 후보와
    # 같은 값이 되므로(원문 자체가 이미 숫자라서) 손해가 없다.
    if len(left_raw) == 5 and left_raw not in dict(left_candidates):
        # 아래에서 left_candidates[:6]만 쓰므로(비용 오름차순 정렬) 맨
        # 뒤에 붙이면 잘려나갈 수 있다 - 비용 0으로 앞에 끼워 넣는다.
        left_candidates = [(left_raw, 0)] + left_candidates

    if not left_candidates:
        return []

    results = []

    # 영문 family 1~4글자 + 숫자 suffix 3~5자리
    for split in range(
        1,
        min(5, len(right_raw)),
    ):
        family = right_raw[:split]
        tail_raw = right_raw[split:]

        if not family.isalpha():
            continue

        for tail_len in (3, 4, 5):
            if len(tail_raw) < tail_len:
                continue

            tail_candidates = _numeric_subsequences(
                tail_raw,
                tail_len,
            )

            for left, left_cost in left_candidates[:6]:
                for tail, tail_cost in tail_candidates[:6]:
                    # 원문을 최대한 그대로 쓴 후보 우선.
                    left_len_penalty = abs(
                        len(left_raw) - 5
                    ) * 3
                    right_len_penalty = abs(
                        len(tail_raw) - tail_len
                    ) * 3

                    family_penalty = (
                        0
                        if len(family) in (1, 2)
                        else len(family) - 2
                    )

                    score = (
                        left_cost
                        + tail_cost
                        + left_len_penalty
                        + right_len_penalty
                        + family_penalty
                    )

                    results.append(
                        (
                            f'{left}-{family}{tail}',
                            score,
                        )
                    )

    # value별 최소비용
    best = {}

    for value, score in results:
        if (
            value not in best
            or score < best[value]
        ):
            best[value] = score

    return sorted(
        best.items(),
        key=lambda x: x[1],
    )


def _parse_plain_candidates(raw: str):
    """99910AJIN000 같은 비하이픈 품번 후보."""
    s = _clean_ocr_token(
        raw
    ).strip('-')

    candidates = []

    # 앞 5자리 + 영문 family + 뒤 숫자 3~5자리.
    for family_start in range(
        5,
        min(8, len(s)),
    ):
        left_raw = s[:family_start]

        left_candidates = _numeric_subsequences(
            left_raw,
            5,
        )

        if not left_candidates:
            continue

        for tail_len in (3, 4, 5):
            if len(s) <= family_start + tail_len:
                continue

            family = s[
                family_start:
                len(s) - tail_len
            ]
            tail_raw = s[
                len(s) - tail_len:
            ]

            if (
                not family
                or not family.isalpha()
            ):
                continue

            tail_candidates = _numeric_subsequences(
                tail_raw,
                tail_len,
            )

            for left, lc in left_candidates[:4]:
                for tail, tc in tail_candidates[:4]:
                    score = (
                        lc
                        + tc
                        + abs(
                            len(left_raw) - 5
                        ) * 3
                    )
                    candidates.append(
                        (
                            left
                            + family
                            + tail,
                            score,
                        )
                    )

    best = {}

    for value, score in candidates:
        if (
            value not in best
            or score < best[value]
        ):
            best[value] = score

    return sorted(
        best.items(),
        key=lambda x: x[1],
    )


def _normalize_part(text: str) -> str:
    """가장 낮은 비용의 품번 후보 하나를 반환.

    실제 최종 결정은 셀의 여러 OCR 결과와 표 전체 패턴을 함께 사용한다.
    """
    s = _clean_ocr_token(text)

    if not s:
        return ''

    if '-' in s:
        candidates = _parse_hyphen_candidates(
            s
        )
    else:
        candidates = _parse_plain_candidates(
            s
        )

    if candidates:
        return candidates[0][0]

    return s


# 코드 리뷰(2026-09-03)에서 발견 - 이 두 함수가 각각 파일 앞쪽에 한 번 더
# 정의돼 있었다(느슨한 정규식 기반, _clean_ocr_token으로 잡음 제거 후
# 판정). 파이썬은 나중 정의가 이긴다 - 실제로는 항상 여기 이 버전(정규화된
# 문자열에 대한 엄격한 fullmatch)만 동작해왔다. 호출부 3곳 중 2곳
# (line ~1003/5147 부근)은 이미 _normalize_part()로 정규화한 값을 넘겨서
# 이 엄격한 버전과 맞게 쓰고 있었다 - 그래서 실제 동작은 안 바꾸고, 절대
# 안 불리던 앞쪽 중복 정의만 지웠다.
def _looks_like_part(text: str) -> bool:
    s = (text or '').upper().strip()

    if re.fullmatch(
        r'\d{5}-[A-Z]{1,4}\d{3,5}',
        s,
    ):
        return True

    if re.fullmatch(
        r'\d{5}[A-Z]{1,10}\d{3,5}',
        s,
    ):
        return True

    return False


def _extract_part_candidate(text: str) -> str:
    return _normalize_part(
        text
    )


def _raw_candidate_quality(raw: str, normalized: str):
    """정규화 전 OCR이 얼마나 이미 품번답게 읽혔는지."""
    raw_clean = _clean_ocr_token(
        raw
    ).strip('-')

    score = 0

    if '-' in raw_clean:
        left, right = raw_clean.split(
            '-',
            1,
        )

        if re.fullmatch(
            r'\d{5}',
            left,
        ):
            score += 35
        elif len(left) == 5:
            score += (
                sum(ch.isdigit() for ch in left)
                * 4
            )
        else:
            score -= abs(
                len(left) - 5
            ) * 6

        # right 자체가 영문+숫자로 깨끗할수록 우선.
        if re.fullmatch(
            r'[A-Z]{1,4}\d{3,5}',
            right,
        ):
            score += 30

    else:
        if re.fullmatch(
            r'\d{5}[A-Z]{1,10}\d{3,5}',
            raw_clean,
        ):
            score += 60

    if _looks_like_part(
        normalized
    ):
        score += 25

    return score


def _ocr_part_candidates(gray_crop):
    """한 셀에서 여러 OCR 후보를 반환.

    핵심:
    - 무조건 확대하지 않는다.
    - 원본/2배 확대 모두 사용한다.
    - PSM 7과 PSM 11만 사용해 속도를 제한한다.
    """
    if (
        gray_crop is None
        or gray_crop.size == 0
    ):
        return []

    whitelist = (
        '0123456789'
        'ABCDEFGHIJKLMNOPQRSTUVWXYZ-'
    )

    images = [
        ('orig', gray_crop, 12),
    ]

    # 이 CAD 폰트는 무조건 확대하면 획이 붙어 오히려 오인식되는 경우가 있다.
    # 원본 + 약간 축소한 이미지를 함께 사용한다.
    try:
        scale08 = cv2.resize(
            gray_crop,
            None,
            fx=0.80,
            fy=0.80,
            interpolation=cv2.INTER_AREA,
        )
        images.append(
            ('scale08', scale08, 9)
        )
    except Exception:
        pass

    candidates = []

    for image_name, image, image_bonus in images:
        for psm, psm_bonus in (
            (7, 12),
            (11, 7),
        ):
            raw = _ocr_text(
                image,
                psm=psm,
                whitelist=whitelist,
            )

            if not raw:
                continue

            raw_clean = _clean_ocr_token(
                raw
            ).strip('-')

            if '-' in raw_clean:
                parsed = _parse_hyphen_candidates(
                    raw_clean
                )
            else:
                parsed = _parse_plain_candidates(
                    raw_clean
                )

            for normalized, parse_cost in parsed[:10]:
                quality = (
                    _raw_candidate_quality(
                        raw_clean,
                        normalized,
                    )
                    + image_bonus
                    + psm_bonus
                    - parse_cost * 3
                )

                candidates.append({
                    'value': normalized,
                    'score': quality,
                    'raw': raw_clean,
                    'image': image_name,
                    'psm': psm,
                })

    # PaddleOCR 후보를 동일한 parser/context 점수 체계에 추가.
    # Paddle 결과를 그대로 확정하지 않고 Tesseract 후보와 경쟁시킨다.
    try:
        paddle_values = _paddle_text_candidates(
            gray_crop
        )
    except Exception:
        paddle_values = []

    for raw, confidence in paddle_values[:6]:
        raw_clean = _clean_ocr_token(
            raw
        ).strip('-')

        if not raw_clean:
            continue

        if '-' in raw_clean:
            parsed = _parse_hyphen_candidates(
                raw_clean
            )
        else:
            parsed = _parse_plain_candidates(
                raw_clean
            )

        for normalized, parse_cost in parsed[:14]:
            try:
                conf_bonus = max(
                    0.0,
                    min(float(confidence), 1.0)
                ) * 35.0
            except Exception:
                conf_bonus = 17.5

            # Paddle은 셀 전체를 한 번에 인식해서 Tesseract 문자 단위
            # 인식보다 '841C7-EK000'처럼 숫자 사이에 글자가 낀 진짜 유효한
            # 품번을 훨씬 잘 읽는다(실측 신뢰도 0.95~0.98). 그런데
            # _raw_candidate_quality가 "대시 앞이 순수 숫자 5자리"에만
            # +35점을 몰아줘서(글자가 섞이면 +16점뿐), Tesseract가 어느
            # 한 패스에서라도 그 글자를 숫자로 잘못 읽으면(예: C->0) 그
            # 구조적 보너스 때문에 오답이 이겨버렸다(64200EK000 사양표:
            # 841C7/841D7이 둘 다 84107로 뭉개짐). Paddle이 고신뢰도로
            # 읽은 그대로인 후보(parse_cost==0, 원문을 하나도 안 고침)는
            # 이 구조적 편향을 뒤집을 만큼 확실한 보너스를 추가로 준다.
            # parse_cost == 0 = Paddle이 읽은 원문을 한 글자도 안 고친
            # 후보. 그 원문을 Paddle이 높은 신뢰도로 읽었다면, 숫자로
            # 뭉갠 쪽(cost>0)보다 우선해야 한다.
            #
            # 중복 해소(_resolve_duplicate_parts)만으로는 부족하다:
            # 841C7/841D7은 뭉개면 둘 다 84107이 되어 중복으로 잡히지만,
            # 716E4-XB000 / 716E4-XF000은 뭉개도 71664-XB000 / 71664-XF000로
            # 서로 달라서 중복이 안 생긴다 - 그래서 그 경로로는 못 살린다.
            verbatim = False

            if parse_cost == 0:
                try:
                    verbatim = float(confidence) >= 0.90
                except Exception:
                    verbatim = False

            verbatim_bonus = 45.0 if verbatim else 0.0

            quality = (
                _raw_candidate_quality(
                    raw_clean,
                    normalized,
                )
                + 28.0
                + conf_bonus
                + verbatim_bonus
                - parse_cost * 3
            )

            candidates.append({
                'value': normalized,
                'score': quality,
                'raw': raw_clean,
                'image': 'paddle',
                'psm': -1,
                # 엔진이 읽은 원문을 한 글자도 안 고친 고신뢰 판독.
                # _context_score_candidate에서 약한 구조 가정(family 길이·
                # tail 길이)으로 이 후보를 깎지 않게 하는 표시다.
                'verbatim': verbatim,
            })

    # 같은 normalized 후보는 최고점 + 반복 보너스.
    grouped = {}

    for item in candidates:
        value = item['value']
        entry = grouped.setdefault(
            value,
            {
                'value': value,
                'score': -999,
                'count': 0,
                'raws': [],
                'verbatim': False,
            },
        )

        entry['score'] = max(
            entry['score'],
            item['score'],
        )
        entry['count'] += 1
        entry['verbatim'] = (
            entry['verbatim']
            or item.get('verbatim', False)
        )
        entry['raws'].append(
            item['raw']
        )

    output = []

    for entry in grouped.values():
        entry['score'] += min(
            entry['count'],
            4,
        ) * 2
        output.append(entry)

    output.sort(
        key=lambda item: (
            item['score'],
            item['count'],
        ),
        reverse=True,
    )

    return output


def _best_part_from_variants(gray_crop):
    """이전 내부 호출 호환 wrapper."""
    candidates = _ocr_part_candidates(
        gray_crop
    )
    return (
        candidates[0]['value']
        if candidates
        else ''
    )


def _ocr_part_cell(gray_crop):
    candidates = _ocr_part_candidates(
        gray_crop
    )

    return (
        candidates[0]['value']
        if candidates
        else ''
    )


def _parse_part_shape(value: str):
    """품번 구조를 field로 분리.

    left(대시 앞)는 보통 순수 숫자 5자리지만, '841C7-EK000'처럼 숫자
    사이에 영문 한 글자가 낀 진짜 유효한 형식도 있다(64200EK000 사양표에서
    Paddle 신뢰도 0.95~0.98로 확인). 예전엔 left를 \\d{5}로만 받아서 이런
    값이 여기서부터 거부되고(-999 취급), family/left 보정 단계와 무관하게
    애초에 후보 경쟁에 낄 수조차 없었다. 5글자이고 글자가 최대 1개까지는
    허용한다 - 2개 이상이면 필드 구분 자체가 어긋났을 가능성이 높으므로
    기존처럼 거부한다.
    """
    m = re.fullmatch(
        r'([0-9A-Z]{5})-([A-Z]{1,4})(\d{3,5})',
        value or '',
    )

    if m:
        left, family, tail = m.groups()
        if sum(ch.isalpha() for ch in left) <= 1:
            return {
                'kind': 'hyphen',
                'left': left,
                'family': family,
                'tail': tail,
                'tail_len': len(tail),
            }

    m = re.fullmatch(
        r'([0-9A-Z]{5})([A-Z]{1,10})(\d{3,5})',
        value or '',
    )

    if m:
        left, family, tail = m.groups()
        if sum(ch.isalpha() for ch in left) <= 1:
            return {
                'kind': 'plain',
                'left': left,
                'family': family,
                'tail': tail,
                'tail_len': len(tail),
            }

    return None


def _learn_table_pattern(candidate_lists):
    """표 전체 후보에서 공통 구조를 학습.

    - row별 최고점 근처 후보만 사용
    - family는 exact mode가 약하면 robust common prefix 사용
    - 숫자 위치는 강한 합의만 보정
    - 3/5/9처럼 실제 CAD 폰트에서 서로 혼동되는 집합은
      60% 이상 + 경쟁 후보가 모두 같은 혼동 집합일 때만 예외적으로 보정
    """
    weighted_shapes = []
    top_shapes = []

    for candidates in candidate_lists:
        if not candidates:
            continue

        top_shape = _parse_part_shape(
            candidates[0]['value']
        )

        if top_shape:
            top_shapes.append(
                top_shape
            )

        best_score = candidates[0][
            'score'
        ]

        for item in candidates:
            diff = (
                best_score
                - item['score']
            )

            if diff > 10:
                break

            shape = _parse_part_shape(
                item['value']
            )

            if not shape:
                continue

            weight = max(
                1,
                11 - int(diff),
            )

            weighted_shapes.append(
                (
                    shape,
                    weight,
                )
            )

    if not weighted_shapes:
        return {}

    def weighted_counts(pairs):
        counts = {}

        for value, weight in pairs:
            counts[value] = (
                counts.get(
                    value,
                    0,
                )
                + weight
            )

        return counts

    def weighted_mode(pairs):
        counts = weighted_counts(
            pairs
        )

        if not counts:
            return (
                None,
                0.0,
                {},
            )

        value, count = max(
            counts.items(),
            key=lambda x: x[1],
        )

        total = sum(
            counts.values()
        )

        return (
            value,
            count / total,
            counts,
        )

    kind, kind_ratio, kind_counts = weighted_mode([
        (
            shape['kind'],
            weight,
        )
        for shape, weight
        in weighted_shapes
    ])

    relevant = [
        (shape, weight)
        for shape, weight
        in weighted_shapes
        if shape['kind'] == kind
    ]

    family, family_ratio, family_counts = weighted_mode([
        (
            shape['family'],
            weight,
        )
        for shape, weight
        in relevant
    ])

    # 계열 이름의 길이 합의. 계열 자체는 XB/XC/XF로 갈려도 "길이 2"라는
    # 건 표 전체가 공유한다 - 아래 공통 접두사 fallback을 쓸 때 'XB'(정답)와
    # 'XBO'(0이 하나 더 붙은 오독)를 갈라내는 유일한 단서라서 같이 학습한다.
    family_len, family_len_ratio, _ = weighted_mode([
        (
            len(shape['family']),
            weight,
        )
        for shape, weight
        in relevant
        if shape['family']
    ])

    # family가 실제 계열 합의가 아니라 공통 접두사 fallback에서 왔는지 여부.
    family_from_prefix = False

    # exact family mode가 약하면 top 후보들의 공통 prefix를 찾는다.
    if family_ratio < 0.65:
        top_families = [
            shape['family']
            for shape in top_shapes
            if (
                shape['kind']
                == kind
                and shape['family']
            )
        ]

        robust_prefix = ''

        if top_families:
            max_len = max(
                len(f)
                for f in top_families
            )

            for length in range(
                1,
                max_len + 1,
            ):
                prefix_counts = {}

                for fam in top_families:
                    if len(fam) < length:
                        continue

                    prefix = fam[
                        :length
                    ]

                    prefix_counts[
                        prefix
                    ] = (
                        prefix_counts.get(
                            prefix,
                            0,
                        )
                        + 1
                    )

                if not prefix_counts:
                    break

                prefix, count = max(
                    prefix_counts.items(),
                    key=lambda x: x[1],
                )

                if (
                    count
                    / len(top_families)
                    >= 0.80
                ):
                    robust_prefix = (
                        prefix
                    )
                else:
                    break

        if robust_prefix:
            family = robust_prefix
            family_ratio = 0.80
            # 이 family는 "표의 진짜 계열"이 아니라 서로 다른 계열들의
            # 공통 접두사일 뿐이다. 채점(_context_score_candidate)에 쓰는 건
            # 괜찮지만, 값을 이 접두사로 깎아 쓰면 안 된다 - XB/XC/XF가 섞인
            # 표에서 공통 접두사 'X'가 잡히는 바람에 제대로 읽은
            # 71650-XC000/71614-XF000까지 전부 71650-X000/71614-X000으로
            # 글자가 지워지는 사고가 실제로 있었다(71610-XB000 사양표:
            # PART NO 24개 전부 오답). 그래서 출처를 표시해 두고,
            # _repair_candidate_with_pattern에서 축소 보정을 건너뛴다.
            family_from_prefix = True

    tail_len, tail_len_ratio, tail_len_counts = weighted_mode([
        (
            shape['tail_len'],
            weight,
        )
        for shape, weight
        in relevant
    ])

    left_consensus = []
    left_ratios = []

    for pos in range(5):
        value, ratio, counts = weighted_mode([
            (
                shape['left'][pos],
                weight,
            )
            for shape, weight
            in relevant
            if len(shape['left']) == 5
        ])

        left_consensus.append(
            value
            if ratio >= 0.80
            else None
        )

        left_ratios.append(
            ratio
        )

    tail_consensus = []
    tail_ratios = []

    if tail_len:
        tail_relevant = [
            (shape, weight)
            for shape, weight
            in relevant
            if (
                shape['tail_len']
                == tail_len
                and (
                    not family
                    or shape['family'].startswith(
                        family
                    )
                )
            )
        ]

        for pos in range(
            int(tail_len)
        ):
            value, ratio, counts = weighted_mode([
                (
                    shape['tail'][pos],
                    weight,
                )
                for shape, weight
                in tail_relevant
            ])

            consensus = None
            competing = set(
                counts.keys()
            )

            # 실제 사양 구분값을 다수결로 덮어쓰지 않도록
            # 일반 숫자 위치는 거의 불변(95% 이상)일 때만 보정.
            if ratio >= 0.95:
                consensus = value

            # 실제 CAD 샘플에서 확인된 9↔3, S→5 혼동만 제한적으로 허용.
            elif (
                value == '9'
                and ratio >= 0.60
                and competing
                and competing.issubset(
                    {
                        '9',
                        '3',
                        '5',
                    }
                )
            ):
                consensus = '9'

            tail_consensus.append(
                consensus
            )

            tail_ratios.append(
                ratio
            )

    return {
        'kind': (
            kind
            if kind_ratio >= 0.70
            else None
        ),
        'family': (
            family
            if family_ratio >= 0.65
            else None
        ),
        'family_from_prefix': family_from_prefix,
        'family_len': (
            int(family_len)
            if family_len and family_len_ratio >= 0.65
            else None
        ),
        'tail_len': (
            int(tail_len)
            if tail_len_ratio >= 0.65
            else None
        ),
        'left_consensus': left_consensus,
        'left_ratios': left_ratios,
        'tail_consensus': tail_consensus,
        'tail_ratios': tail_ratios,
    }


def _context_score_candidate(item, pattern):
    shape = _parse_part_shape(
        item['value']
    )

    if not shape:
        return -999

    score = item['score']

    if pattern.get('kind'):
        score += (
            30
            if shape['kind']
            == pattern['kind']
            else -40
        )

    # 참고(시도했다가 되돌린 것): verbatim(엔진이 원문 그대로 고신뢰로
    # 읽음) 후보를 아래 구조 벌점(계열 길이·꼬리 자릿수)에서 면제해 보면
    # 84199-N9000은 살릴 수 있지만, 같은 표의 64300-EK000이 64900-EK000으로,
    # 66700-ET030이 66700-ET090으로 깨졌다(26/27 -> 22/27). 고신뢰 판독도
    # 3을 9로 읽는 오독이 있어서, 구조 벌점이 그걸 실제로 잡아주고 있다.
    # 그래서 면제는 하지 않는다 - verbatim은 점수 가산(+45)까지만 쓴다.

    family = pattern.get(
        'family'
    )

    if family:
        if pattern.get('family_from_prefix'):
            # family가 서로 다른 계열의 공통 접두사일 뿐이면(XB/XC/XF -> X)
            # 정확히 일치하는 것만 인정하면 안 된다 - 그러면 제대로 읽은
            # 71650-XC000(계열 XC)이 -35, 글자가 지워진 71650-X000(계열 X)이
            # +30을 받아 65점 차로 정답이 묻힌다(실제로 겪음: 71610 사양표
            # PART NO 24개 전부 오답). 접두사로 시작하기만 하면 인정한다.
            score += (
                30
                if shape['family'].startswith(family)
                else -35
            )

            # 다만 접두사만 보면 'XB'(정답)와 'XBO'(0이 하나 더 붙은 오독)가
            # 똑같이 통과한다 - 표 전체가 공유하는 계열 길이로 갈라낸다.
            # verbatim(두 엔진이 그대로 읽은 고신뢰 판독)은 예외.
            family_len = pattern.get('family_len')
            if family_len:
                score += (
                    20
                    if len(shape['family']) == family_len
                    else -12
                )
        else:
            score += (
                30
                if shape['family'] == family
                else -35
            )

    tail_len = pattern.get(
        'tail_len'
    )

    if tail_len:
        # 표에 계열이 여럿 섞여 있으면(family_from_prefix) "표 전체가 같은
        # 꼬리 자릿수"라는 가정이 약해진다 - 실제로 64200 사양표는 대부분
        # EK000(3자리)인데 84199-N9000만 4자리다. 그 행을 -45로 때리면
        # 원점수 1위(202점)인 정답이 오답에 밀린다. 계열이 하나로 확실한
        # 표에서는 기존대로 강하게 유지한다.
        # 벌점만 낮추고 가점을 그대로 두면, 이번엔 꼬리가 한 자리 잘린
        # 후보(84199-N900)가 "3자리 일치"로 +35를 받아 정답(84199-N9000)을
        # 이겨버린다. 계열이 섞인 표에서는 가점·벌점을 같이 낮춘다.
        if pattern.get('family_from_prefix'):
            match_bonus, mismatch_penalty = 12, -15
        else:
            match_bonus, mismatch_penalty = 35, -45

        score += (
            match_bonus
            if shape['tail_len'] == tail_len
            else mismatch_penalty
        )

    # family_from_prefix일 때는(표에 서로 다른 품번 계열이 섞여 있을 때)
    # 이 점수 가점/감점도 건너뛴다. _repair_candidate_with_pattern의 직접
    # 강제 보정은 이미 이 조건으로 막아뒀는데, 여기(순위 매기기용 점수)는
    # 안 막아둬서 - 이미 정답으로 뽑힌 '841C7-EK000'이 이 함수 안에서
    # 다시 매겨질 때(_repair_candidate_with_pattern이 재파싱 후 재랭킹함)
    # position 3(consensus '0')에서 -5, 경쟁 후보 '84107-EK000'은 +8을
    # 받아 13점 차로 역전당하는 사고가 실제로 있었다(64200EK000 사양표:
    # 최종 선택까지는 841C7이 이겼는데 repair 단계에서 다시 84107로
    # 뒤집힘). 이유는 위 family 처리와 동일.
    skip_position_consensus = pattern.get('family_from_prefix')

    for i, expected in enumerate(
        pattern.get(
            'left_consensus',
            [],
        )
    ):
        if expected is None or skip_position_consensus:
            continue

        if shape['left'][i] == expected:
            score += 8
        else:
            score -= 5

    for i, expected in enumerate(
        pattern.get(
            'tail_consensus',
            [],
        )
    ):
        if (
            expected is None
            or skip_position_consensus
            or i >= len(shape['tail'])
        ):
            continue

        if shape['tail'][i] == expected:
            score += 8
        else:
            score -= 5

    return score


def _repair_candidate_with_pattern(value, pattern, verbatim=False):
    """후보를 패턴 구조로 재해석한 뒤 강한 위치 합의를 적용.

    verbatim=True(두 엔진이 원문 그대로 고신뢰로 읽어낸 값)이면 재해석을
    건너뛴다. 순위 단계에서 이미 정답으로 뽑힌 값이 여기서 다시 다른
    문자열로 바뀌는 사고가 있었다 - 84199-N9000이 1위로 뽑혔는데 이
    함수가 꼬리를 잘라 84199-N900으로 돌려줬다(재해석 안에서는 verbatim
    가산점이 없어서 짧은 쪽이 이긴다). 아래 자리별 합의 보정은 그대로
    적용되지만 그건 family_from_prefix 표에서는 어차피 건너뛴다.
    """
    if not value:
        return value

    if verbatim:
        return value

    if '-' in value:
        reparsed = _parse_hyphen_candidates(
            value
        )
    else:
        reparsed = _parse_plain_candidates(
            value
        )

    generated = []

    for candidate, parse_cost in reparsed:
        item = {
            'value': candidate,
            'score': 50 - parse_cost * 2,
        }

        generated.append(
            (
                _context_score_candidate(
                    item,
                    pattern,
                ),
                -parse_cost,
                candidate,
            )
        )

    original_item = {
        'value': value,
        'score': 55,
    }

    generated.append(
        (
            _context_score_candidate(
                original_item,
                pattern,
            ),
            0,
            value,
        )
    )

    generated.sort(
        reverse=True
    )

    best = (
        generated[0][2]
        if generated
        else value
    )

    shape = _parse_part_shape(
        best
    )

    if not shape:
        return best

    # family가 common prefix이면 더 긴 잘못된 family를 prefix로 줄일 수 있다.
    family = pattern.get(
        'family'
    )

    # 단, 그 family 자체가 "서로 다른 계열들의 공통 접두사"로 만들어진
    # 것이면(XB/XC/XF -> X) 축소하면 안 된다 - 제대로 읽은 글자를 지운다.
    if pattern.get('family_from_prefix'):
        family = None

    if family:
        if (
            shape['family']
            != family
            and shape['family'].startswith(
                family
            )
        ):
            # 잘못 family로 들어간 뒤 문자를 숫자 tail 앞으로 돌려 재해석.
            right_extra = shape[
                'family'
            ][
                len(family):
            ]

            raw_rebuild = (
                shape['left']
                + (
                    '-'
                    if shape['kind']
                    == 'hyphen'
                    else ''
                )
                + family
                + right_extra
                + shape['tail']
            )

            if shape['kind'] == 'hyphen':
                more = _parse_hyphen_candidates(
                    raw_rebuild
                )
            else:
                more = _parse_plain_candidates(
                    raw_rebuild
                )

            if more:
                matching = []

                for candidate, cost in more:
                    s = _parse_part_shape(
                        candidate
                    )

                    if not s:
                        continue

                    if (
                        s['family'] == family
                        and (
                            not pattern.get(
                                'tail_len'
                            )
                            or s[
                                'tail_len'
                            ]
                            == pattern[
                                'tail_len'
                            ]
                        )
                    ):
                        matching.append(
                            (
                                cost,
                                candidate,
                            )
                        )

                if matching:
                    best = min(
                        matching,
                        key=lambda x: x[0],
                    )[1]
                    shape = _parse_part_shape(
                        best
                    )

    if not shape:
        return best

    # 강한 공통 숫자 위치를 직접 보정.
    #
    # 단, family가 여러 계열의 공통 접두사(family_from_prefix)로 만들어진
    # 표라면 이 자리 보정을 건너뛴다. left_consensus/tail_consensus는 표
    # 전체 행의 자리별 다수결일 뿐인데, 한 표 안에 서로 다른 품번 계열
    # (예: 64300/66700/71201/71202/84199)이 섞여 있으면 그 다수결이 아무
    # 의미가 없다 - 실제로 84199-N9000(OCR이 이미 정확히 읽음)이 표의
    # 다른 다수 행(64300/66700/71201/71202 등)의 숫자 자리에 끌려가서
    # 84103-NS000으로 바뀌는 사고가 있었다(64200EK000 사양표 테스트).
    # family가 진짜 표 전체의 단일 계열 합의일 때(family_from_prefix=False)
    # 만 이 자리 보정이 안전하다.
    left = list(
        shape['left']
    )

    if not pattern.get('family_from_prefix'):
        for i, expected in enumerate(
            pattern.get(
                'left_consensus',
                [],
            )
        ):
            if expected is not None:
                left[i] = expected

    tail = list(
        shape['tail']
    )

    if (
        not pattern.get('family_from_prefix')
        and pattern.get(
            'tail_len'
        )
        == len(tail)
    ):
        for i, expected in enumerate(
            pattern.get(
                'tail_consensus',
                [],
            )
        ):
            if expected is not None:
                tail[i] = expected

    family_value = shape[
        'family'
    ]

    if (
        family
        and family_value.startswith(
            family
        )
    ):
        family_value = family

    if shape['kind'] == 'hyphen':
        return (
            ''.join(left)
            + '-'
            + family_value
            + ''.join(tail)
        )

    return (
        ''.join(left)
        + family_value
        + ''.join(tail)
    )


def _choose_parts_with_context(candidate_lists):
    """모든 행 후보를 표 전체 패턴과 함께 최종 선택."""
    pattern = _learn_table_pattern(
        candidate_lists
    )

    chosen = []
    ranked_lists = []

    for candidates in candidate_lists:
        if not candidates:
            chosen.append('')
            ranked_lists.append([])
            continue

        ranked = sorted(
            candidates,
            key=lambda item: (
                _context_score_candidate(
                    item,
                    pattern,
                ),
                item['score'],
            ),
            reverse=True,
        )

        ranked_lists.append(ranked)

        value = ranked[0][
            'value'
        ]

        value = _repair_candidate_with_pattern(
            value,
            pattern,
            verbatim=ranked[0].get('verbatim', False),
        )

        chosen.append(value)

    chosen = _resolve_duplicate_parts(
        chosen,
        ranked_lists,
        pattern,
    )

    return chosen, pattern


def _collapse_left_to_digits(value):
    """품번 대시 앞부분에 낀 영문을 가장 그럴듯한 숫자로 뭉갠 값.

    '841D7-EK000' -> '84107-EK000'. 중복 해소에서 "이 후보를 뭉개면
    문제의 중복값이 되는가"를 판정하는 데 쓴다. family(대시 뒤 영문)는
    원래 글자가 맞으므로 건드리지 않는다.
    """
    shape = _parse_part_shape(value)

    if not shape:
        return None

    digits = []

    for ch in shape['left']:
        if ch.isdigit():
            digits.append(ch)
            continue

        options = _numeric_options(ch)

        if not options:
            return None

        digits.append(
            min(
                options,
                key=lambda option: option[1],
            )[0]
        )

    return (
        ''.join(digits)
        + ('-' if shape['kind'] == 'hyphen' else '')
        + shape['family']
        + shape['tail']
    )


# OCR 품번 보정: IGES에서 이미 뽑아둔 실제 판넬 품번 후보군에 맞춰 OCR
# 결과를 스냅한다(read_spec_image의 known_part_numbers).
#
# 일부러 아주 보수적으로 설계했다 - 처음에는 편집거리 기반으로 "제일
# 가까운 후보"에 스냅했는데, 실제 데이터로 검증하다가 '71813-XB000'
# (실제로 존재하는 품번, OCR도 맞게 읽음)이 후보군에 '71823-XB000'만
# 있다는 이유로 그쪽으로 잘못 보정되는 사고를 확인했다(1↔2는 이 폰트에서
# 실제로 헷갈리는 모양이 아닌데도 "그나마 제일 가까우니까" 골라버림).
# 그래서 규칙을 훨씬 좁혔다:
#   - 구두점(하이픈/공백)만 다르면 그대로 후보로 스냅(항상 안전)
#   - 그 외에는 정규화 후 길이가 완전히 같고, 다른 자리가 전부 아래
#     "실제로 이 폰트에서 헷갈리는 글자쌍"뿐일 때만 보정한다.
#   - 삽입/삭제가 필요하거나(글자 수가 다르거나), 혼동쌍이 아닌 자리가
#     하나라도 있으면 - 아무리 "제일 가까운" 후보여도 절대 추측해서
#     바꾸지 않는다. 원래 OCR 값을 그대로 둔다.
# 이 모듈 전체의 "확실하지 않으면 만들어내지 않는다" 원칙과 동일한
# 기준이다 - 자신 없는 보정은 안 하는 게, 틀린 보정보다 낫다.
_CONFUSABLE_GROUPS = [
    {'0', 'O', 'Q', 'D'},
    {'1', 'I', 'L'},
    {'5', 'S'},
    {'6', 'G'},
    {'8', 'B'},
    {'2', 'Z'},
]
_CONFUSABLE_PAIRS = set()
for _group in _CONFUSABLE_GROUPS:
    for _a in _group:
        for _b in _group:
            if _a != _b:
                _CONFUSABLE_PAIRS.add((_a, _b))

_NORMALIZE_FOR_MATCH_RE = re.compile(r'[\s\-]')


def _normalize_for_match(s):
    return _NORMALIZE_FOR_MATCH_RE.sub('', s.upper())


def _confusable_only_diff(a, b):
    """a, b가 같은 길이이고, 다른 자리가 전부 혼동쌍뿐이면 그 자리 수를,
    아니면 None을 반환(=이 후보로는 보정 불가)."""
    if len(a) != len(b):
        return None
    diff = 0
    for ca, cb in zip(a, b):
        if ca == cb:
            continue
        if (ca, cb) not in _CONFUSABLE_PAIRS:
            return None
        diff += 1
    return diff


def _correct_part_number(raw, known_part_numbers):
    """OCR 품번을 known_part_numbers(IGES 추출 실제 품번군)에 맞춰 보정.
    반환: (사용할 품번, 보정했으면 원래 OCR값 아니면 None)."""
    if not known_part_numbers or not raw:
        return raw, None
    if raw in known_part_numbers:
        return raw, None

    raw_norm = _normalize_for_match(raw)
    matches = []   # [(후보, 혼동쌍 개수), ...]
    for cand in known_part_numbers:
        cand_norm = _normalize_for_match(cand)
        if cand_norm == raw_norm:
            # 구두점(하이픈/공백)만 다름 - 내용은 완전히 같으므로 항상 안전.
            return cand, raw
        diff = _confusable_only_diff(raw_norm, cand_norm)
        if diff is not None:
            matches.append((cand, diff))

    if not matches:
        return raw, None
    matches.sort(key=lambda x: x[1])
    best_cand, best_diff = matches[0]
    if len(matches) > 1 and matches[1][1] == best_diff:
        return raw, None   # 동점 후보가 여럿 - 어느 쪽인지 확정 못 함
    return best_cand, raw


def _resolve_duplicate_parts(chosen, ranked_lists, pattern):
    """서로 다른 행이 같은 품번으로 확정됐으면 갈라낸다.

    사양표 PART NO 열은 행마다 서로 다른 품번이다 - 같은 값이 두 줄에
    나왔다면 둘 중 최소 한 줄은 OCR 오독이다(사용자 표현으로 "한 줄이
    짤리는" 현상 - 뒤에서 dict로 합쳐지며 실제로 한 행이 사라진다).

    이게 특히 중요한 이유: '841C7-EK000'/'841D7-EK000'처럼 숫자 사이에
    낀 영문 한 글자만 다른 품번들은, 그 글자를 숫자로 뭉개면(C->0, D->0)
    둘 다 '84107-EK000'이 되어 완전히 같아진다. 반대로 그 글자가 진짜
    오독이었던 경우(71610 사양표의 716E4 -> 71664)는 뭉개도 XB/XF로
    갈려서 중복이 생기지 않는다. 즉 "뭉갰더니 중복이 생겼다"는 것 자체가
    그 글자가 진짜라는 강한 근거다 - 신뢰도만으로는 두 경우를 구분할 수
    없었다(둘 다 Paddle 신뢰도 0.95+였다).

    중복된 행들에 대해서만, 아직 아무도 쓰지 않은 값 중 가장 점수가 높은
    후보로 바꾼다. 대안이 없으면 그대로 둔다 - 억지로 만들어내지 않는다.
    """
    counts = {}
    for value in chosen:
        if value:
            counts[value] = counts.get(value, 0) + 1

    duplicated = {v for v, n in counts.items() if n > 1}
    if not duplicated:
        return chosen

    result = list(chosen)
    used = {v for v in chosen if v and v not in duplicated}

    for i, value in enumerate(result):
        if not value or value not in duplicated:
            continue

        alternatives = []
        for item in ranked_lists[i]:
            candidate = _repair_candidate_with_pattern(
                item['value'],
                pattern,
                verbatim=item.get('verbatim', False),
            )
            if candidate and candidate not in used:
                alternatives.append(candidate)

        # 1순위: "글자를 살린 채 뭉개면 바로 이 중복값이 되는" 후보.
        # 중복이 생겼다는 건 대시 앞에 낀 영문을 숫자로 잘못 뭉갰다는
        # 뜻이므로, 되돌릴 정답은 "글자를 살린 같은 셀 판독"이다.
        # 예) 중복값 84107-EK000 <- 841C7 / 841D7을 각각 뭉갠 결과.
        # 그래서 두 행을 841C7-EK000 / 841D7-EK000으로 되돌린다.
        # 단순히 점수 다음 후보를 고르면 전혀 다른 84102-EK000을
        # 골라버린다(실제로 겪음).
        #
        # 중복 그룹의 첫 행도 예외 없이 검사한다 - 예전엔 첫 행을 그대로
        # 뒀는데, 그러면 841C7 쪽이 84107로 남아 절반만 고쳐졌다.
        replacement = None
        for candidate in alternatives:
            if (
                candidate != value
                and _collapse_left_to_digits(candidate) == value
            ):
                replacement = candidate
                break

        if replacement is not None:
            result[i] = replacement
            used.add(replacement)
            continue

        # 글자를 살린 근거가 없으면, 이 값을 아직 아무도 안 썼을 때만
        # 그대로 둔다(중복 그룹에서 한 행은 원래 값을 가질 수 있다).
        if value not in used:
            used.add(value)
            continue

        # 그마저도 겹치면 점수가 가장 높은 미사용 후보로 물러난다.
        if alternatives:
            result[i] = alternatives[0]
            used.add(alternatives[0])

    return result


def _read_image(path: str):
    """Windows 한글/유니코드 경로에서도 이미지를 안전하게 읽는다.

    cv2.imread()는 Windows에서 다음처럼 한글이 포함된 경로를
    환경에 따라 읽지 못할 수 있다.

        C:\\Users\\...\\기업프로젝트\\...\\spec.png

    그래서 파일 바이트는 Python/numpy로 읽고,
    OpenCV에는 메모리 버퍼를 넘겨 imdecode() 한다.
    """
    path = os.path.abspath(path)

    if not os.path.isfile(path):
        raise SpecImageReadError(
            f'이미지 파일이 존재하지 않습니다: {path}'
        )

    try:
        data = np.fromfile(path, dtype=np.uint8)
    except Exception as e:
        raise SpecImageReadError(
            f'이미지 파일을 읽을 수 없습니다: {path}\n{e}'
        ) from e

    if data.size == 0:
        raise SpecImageReadError(
            f'이미지 파일이 비어 있습니다: {path}'
        )

    try:
        img = cv2.imdecode(data, cv2.IMREAD_COLOR)
    except Exception as e:
        raise SpecImageReadError(
            f'OpenCV 이미지 디코딩 실패: {path}\n{e}'
        ) from e

    if img is None:
        raise SpecImageReadError(
            f'이미지 형식을 해석할 수 없습니다: {path}'
        )

    return img


def _upscale_and_binarize(img):
    """흐린 표 대응용 확대 + 대비 + 이진화."""
    h, w = img.shape[:2]

    # 너무 작은 캡처만 확대. 큰 이미지까지 무조건 3배 하면 메모리만 낭비.
    scale = 3.0 if max(h, w) < 1600 else 2.0 if max(h, w) < 2600 else 1.0
    if scale != 1.0:
        img = cv2.resize(
            img, None, fx=scale, fy=scale,
            interpolation=cv2.INTER_CUBIC,
        )

    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    # 국소 대비 강화.
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    gray = clahe.apply(gray)

    # 약한 blur 뒤 adaptive threshold.
    blur = cv2.GaussianBlur(gray, (3, 3), 0)
    binary = cv2.adaptiveThreshold(
        blur,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY_INV,
        31,
        13,
    )
    return img, gray, binary


def _projection_lines(mask, axis: int, min_strength_ratio=0.35, merge_gap=6):
    """수평/수직 선 위치를 projection으로 모아 중심 좌표 목록 반환."""
    import numpy as np

    proj = mask.sum(axis=axis) / 255.0
    length = mask.shape[axis]
    threshold = max(8, length * min_strength_ratio)

    indices = [i for i, v in enumerate(proj) if v >= threshold]
    if not indices:
        return []

    groups = [[indices[0]]]
    for idx in indices[1:]:
        if idx - groups[-1][-1] <= merge_gap:
            groups[-1].append(idx)
        else:
            groups.append([idx])

    return [int(round(sum(g) / len(g))) for g in groups]


def _detect_grid(binary):
    """표 선 검출 후 (grid_mask, vertical_xs, horizontal_ys)."""
    import numpy as np

    h, w = binary.shape

    horizontal = cv2.morphologyEx(
        binary,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (max(25, w // 18), 1),
        ),
    )
    vertical = cv2.morphologyEx(
        binary,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (1, max(20, h // 22)),
        ),
    )

    grid = cv2.bitwise_or(horizontal, vertical)

    # 전체 이미지 projection은 위쪽 연결선까지 섞이므로 일단 얻되,
    # 실제 table bbox를 잡은 뒤 다시 내부 projection을 계산한다.
    return grid


def _find_main_table_bbox(grid):
    """메인 PART/QTY 표의 bbox를 찾는다.

    상단 사양코드 박스와 QTY 연결선이 메인 표에 붙어 있으면 connected
    component 하나로 합쳐질 수 있으므로 "가장 큰 contour"만 쓰면 상단
    박스까지 표로 오인한다.

    대신 수평선을 따로 찾아 가장 넓은 수평선들이 반복되는 구간을 메인 표로
    본다. 실제 도면에서 상단 사양코드 박스는 폭이 좁고, 아래 PART/QTY
    표의 가로선은 훨씬 길게 반복되는 특징을 이용한다.
    """
    h, w = grid.shape

    horizontal = cv2.morphologyEx(
        grid,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (max(25, w // 18), 1),
        ),
    )

    contours, _ = cv2.findContours(
        horizontal,
        cv2.RETR_EXTERNAL,
        cv2.CHAIN_APPROX_SIMPLE,
    )

    rects = []
    for cnt in contours:
        x, y, cw, ch = cv2.boundingRect(cnt)
        if cw >= w * 0.20:
            rects.append((x, y, cw, ch))

    if not rects:
        return None

    max_width = max(r[2] for r in rects)

    # 메인 표의 긴 수평선만 사용.
    long_lines = [
        r for r in rects
        if r[2] >= max_width * 0.85
    ]

    if len(long_lines) < 2:
        return None

    long_lines.sort(key=lambda r: r[1])

    x1 = min(r[0] for r in long_lines)
    x2 = max(r[0] + r[2] for r in long_lines)
    y1 = min(r[1] + r[3] // 2 for r in long_lines)
    y2 = max(r[1] + r[3] // 2 for r in long_lines)

    if x2 <= x1 or y2 <= y1:
        return None

    return (x1, y1, x2 - x1, y2 - y1)


def _line_positions_in_table(grid, bbox):
    """메인 표 내부의 세로/가로 격자선 좌표."""
    x, y, w, h = bbox

    # bbox 끝 수평선이 포함되도록 조금 확장.
    y0 = max(0, y - 4)
    y3 = min(grid.shape[0], y + h + 5)
    x0 = max(0, x - 4)
    x3 = min(grid.shape[1], x + w + 5)

    roi = grid[y0:y3, x0:x3]
    rh, rw = roi.shape

    horizontal = cv2.morphologyEx(
        roi,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (max(25, rw // 18), 1),
        ),
    )
    vertical = cv2.morphologyEx(
        roi,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (1, max(20, rh // 15)),
        ),
    )

    local_xs = _projection_lines(
        vertical,
        axis=0,
        min_strength_ratio=0.25,
    )
    local_ys = _projection_lines(
        horizontal,
        axis=1,
        min_strength_ratio=0.45,
    )

    xs = sorted({x0 + v for v in local_xs})
    ys = sorted({y0 + v for v in local_ys})

    def merge(vals, gap=8):
        if not vals:
            return []
        groups = [[vals[0]]]
        for v in vals[1:]:
            if v - groups[-1][-1] <= gap:
                groups[-1].append(v)
            else:
                groups.append([v])
        return [int(sum(g) / len(g)) for g in groups]

    return merge(xs), merge(ys)


def _ocr_text(img, psm=7, whitelist=None):
    config = f'--oem 3 --psm {psm}'
    if whitelist:
        config += f' -c tessedit_char_whitelist={whitelist}'
    text = pytesseract.image_to_string(img, config=config, timeout=TESSERACT_TIMEOUT_SEC)
    return (text or '').strip()


def _ocr_tokens_with_boxes(gray):
    """전체 이미지 OCR 토큰 + 좌표."""
    data = pytesseract.image_to_data(
        gray,
        config='--oem 3 --psm 11',
        output_type=Output.DICT,
        timeout=TESSERACT_TIMEOUT_SEC,
    )
    tokens = []
    for i, text in enumerate(data.get('text', [])):
        text = (text or '').strip()
        if not text:
            continue
        conf_raw = data.get('conf', ['-1'])[i]
        try:
            conf = float(conf_raw)
        except Exception:
            conf = -1
        if conf < 15:
            continue
        tokens.append({
            'text': text,
            'conf': conf,
            'x': int(data['left'][i]),
            'y': int(data['top'][i]),
            'w': int(data['width'][i]),
            'h': int(data['height'][i]),
        })
    return tokens



def _merge_positions(values, gap=8):
    """가까운 선 좌표를 하나의 중심 좌표로 병합."""
    values = sorted(
        int(v)
        for v in values
    )

    if not values:
        return []

    groups = [
        [values[0]]
    ]

    for value in values[1:]:
        if (
            value
            - groups[-1][-1]
            <= gap
        ):
            groups[-1].append(
                value
            )
        else:
            groups.append(
                [value]
            )

    return [
        int(
            round(
                sum(group)
                / len(group)
            )
        )
        for group in groups
    ]


def _prepare_cell_variants(gray_crop):
    """같은 셀을 여러 전처리로 만들어 OCR 성공률을 높인다."""
    if gray_crop is None or gray_crop.size == 0:
        return []

    variants = [gray_crop]

    try:
        _, otsu = cv2.threshold(
            gray_crop,
            0,
            255,
            cv2.THRESH_BINARY + cv2.THRESH_OTSU,
        )
        variants.append(otsu)
    except Exception:
        pass

    try:
        adaptive = cv2.adaptiveThreshold(
            gray_crop,
            255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
            cv2.THRESH_BINARY,
            21,
            9,
        )
        variants.append(adaptive)
    except Exception:
        pass

    try:
        enlarged = cv2.resize(
            gray_crop,
            None,
            fx=1.7,
            fy=1.7,
            interpolation=cv2.INTER_CUBIC,
        )
        variants.append(enlarged)
    except Exception:
        pass

    return variants


def _ocr_part_cell(gray_crop):
    """PART NO 셀 OCR - CAD 폰트 대응 점수 기반 선택."""
    return _best_part_from_variants(
        gray_crop
    )


def _ocr_header_cell(gray, x1, y1, x2, y2):
    crop = gray[
        max(0, y1 + 1):max(0, y2 - 1),
        max(0, x1 + 1):max(0, x2 - 1),
    ]

    text = _ocr_text(
        crop,
        psm=7,
    ).upper()

    return re.sub(
        r'[^A-Z0-9]',
        '',
        text,
    )


def _infer_columns_structurally(gray, xs, ys, header_idx):
    """열 폭/위치 구조를 기준으로 PART NO/PART NAME/QTY를 결정.

    기본 구조:
        I/NO | PART NO | PART NAME | QTY | QTY | ...

    특정 픽셀 폭을 하드코딩하지 않고 열 간 상대 폭을 사용한다.
    """
    ncols = len(xs) - 1

    if ncols < 4:
        raise SpecImageReadError(
            f'표 열 수가 너무 적습니다: {ncols}'
        )

    widths = [
        xs[i + 1] - xs[i]
        for i in range(ncols)
    ]

    # Header OCR은 보정용.
    y1 = ys[header_idx]
    y2 = ys[header_idx + 1]

    headers = [
        _ocr_header_cell(
            gray,
            xs[i],
            y1,
            xs[i + 1],
            y2,
        )
        for i in range(ncols)
    ]

    # 1) PART NAME: 대체로 메인 정보열 중 가장 넓음.
    # 오른쪽 QTY 좁은 열이 여러 개여도 개별 폭은 작다.
    search_end = max(
        3,
        int(round(ncols * 0.78)),
    )
    search_end = min(
        search_end,
        ncols,
    )

    part_name_col = max(
        range(search_end),
        key=lambda i: widths[i],
    )

    for i, token in enumerate(headers):
        if 'PARTNAME' in token:
            part_name_col = i
            break

    # 2) PART NO: PART NAME 바로 왼쪽이 기본.
    part_no_col = (
        part_name_col - 1
        if part_name_col >= 1
        else None
    )

    # Header가 명확하면 보정.
    for i, token in enumerate(headers):
        if (
            i < part_name_col
            and (
                token == 'PARTNO'
                or token.startswith('PARTNO')
                or (
                    token.startswith('PART')
                    and 'NAME' not in token
                )
            )
        ):
            part_no_col = i
            break

    if part_no_col is None:
        raise SpecImageReadError(
            '표 구조에서 PART NO 열을 결정하지 못했습니다.'
        )

    # 3) I/NO: PART NO 왼쪽의 좁은 열.
    index_col = None

    if part_no_col >= 1:
        left = part_no_col - 1

        if (
            widths[left]
            <= widths[part_no_col] * 0.80
        ):
            index_col = left

    for i, token in enumerate(headers):
        if token in ('INO', 'NO', 'INO0'):
            index_col = i
            break

    # 4) QTY: PART NAME 오른쪽의 연속된 좁은 열.
    qty_candidates = list(
        range(
            part_name_col + 1,
            ncols,
        )
    )

    if not qty_candidates:
        raise SpecImageReadError(
            'PART NAME 오른쪽에 QTY 후보 열이 없습니다.'
        )

    qty_rev = []

    # 가장 오른쪽 열 폭을 QTY 기준 폭으로 시작.
    ref_width = widths[
        qty_candidates[-1]
    ]

    for ci in reversed(
        qty_candidates
    ):
        width = widths[ci]

        narrow_vs_name = (
            width
            <= widths[part_name_col] * 0.60
        )

        similar = (
            ref_width * 0.45
            <= width
            <= ref_width * 2.20
        )

        if narrow_vs_name and similar:
            qty_rev.append(ci)
            ref_width = (
                ref_width * 0.7
                + width * 0.3
            )
        elif qty_rev:
            break

    qty_cols = list(
        reversed(qty_rev)
    )

    # Header QTY가 감지됐다면 해당 열부터 오른쪽 전체를 QTY로 보정.
    header_qty = [
        i
        for i, token in enumerate(headers)
        if token.startswith('QTY')
    ]

    if header_qty:
        qstart = min(header_qty)

        if qstart > part_name_col:
            qty_cols = list(
                range(qstart, ncols)
            )

    if not qty_cols:
        raise SpecImageReadError(
            '표 구조에서 QTY 열을 찾지 못했습니다.'
        )

    # 5) PART NO 열을 실제 셀 샘플로 검증.
    sample_rows = range(
        header_idx + 1,
        min(
            len(ys) - 1,
            header_idx + 9,
        ),
    )

    def hit_ratio(col):
        hits = 0
        total = 0

        for ri in sample_rows:
            crop = gray[
                ys[ri] + 2:ys[ri + 1] - 2,
                xs[col] + 2:xs[col + 1] - 2,
            ]

            if crop.size == 0:
                continue

            total += 1

            if _ocr_part_cell(crop):
                hits += 1

        return (
            hits / total
            if total
            else 0.0
        )

    current_ratio = hit_ratio(
        part_no_col
    )

    # 구조 후보가 약하면 PART NAME 왼쪽 주변 열만 제한적으로 재검토.
    if current_ratio < 0.35:
        candidates = []

        for ci in range(
            max(0, part_no_col - 2),
            min(part_name_col, part_no_col + 3),
        ):
            candidates.append(
                (
                    hit_ratio(ci),
                    ci,
                )
            )

        if candidates:
            best_ratio, best_col = max(
                candidates
            )

            if best_ratio >= 0.35:
                part_no_col = best_col
                current_ratio = best_ratio

    return {
        'index_col': index_col,
        'part_no_col': part_no_col,
        'part_name_col': part_name_col,
        'qty_cols': qty_cols,
        'headers': headers,
        'widths': widths,
        'part_sample_ratio': current_ratio,
    }


def _repair_spec_names_from_parts(spec_names, part_numbers):
    """상단 사양코드는 PART NO의 구조만 참고한다.

    숫자 suffix 값 자체는 절대로 PART NO에서 복사하지 않는다.
    """
    shapes = [
        _parse_part_shape(p)
        for p in part_numbers
    ]
    shapes = [
        s for s in shapes if s
    ]

    if not shapes:
        return list(spec_names), []

    # PART NO에서 family / tail length만 학습.
    families = {}
    tail_lengths = {}

    for shape in shapes:
        families[shape['family']] = (
            families.get(
                shape['family'],
                0,
            )
            + 1
        )
        tail_lengths[shape['tail_len']] = (
            tail_lengths.get(
                shape['tail_len'],
                0,
            )
            + 1
        )

    family = max(
        families,
        key=families.get,
    )
    tail_len = max(
        tail_lengths,
        key=tail_lengths.get,
    )

    repaired = []
    warnings = []

    for original in spec_names:
        value = _normalize_part(
            original
        )
        shape = _parse_part_shape(
            value
        )

        if not shape:
            repaired.append(
                value
            )
            continue

        # 숫자 suffix 값은 그대로 둔다.
        if shape['family'] != family:
            a = shape['family']
            b = family

            distance = (
                sum(
                    1
                    for x, y in zip(a, b)
                    if x != y
                )
                + abs(len(a) - len(b))
            )

            if distance <= 1:
                old_value = value
                shape['family'] = family

                if shape['kind'] == 'hyphen':
                    value = (
                        shape['left']
                        + '-'
                        + family
                        + shape['tail']
                    )
                else:
                    value = (
                        shape['left']
                        + family
                        + shape['tail']
                    )

                if value != old_value:
                    warnings.append(
                        f'상단 사양코드 family 보정: '
                        f'{old_value} -> {value}'
                    )

        repaired.append(
            value
        )

    return repaired, warnings


def _validate_ocr_result(
    spec_names,
    qty_cols,
    data_row_count,
    recognized_parts,
):
    """잘못된 OCR을 결과표 생성까지 보내지 않기 위한 강제 검증."""
    errors = []

    if not spec_names:
        errors.append(
            '사양코드를 한 건도 인식하지 못했습니다.'
        )

    if not qty_cols:
        errors.append(
            'QTY 열을 한 개도 찾지 못했습니다.'
        )

    if len(spec_names) != len(qty_cols):
        errors.append(
            f'사양코드 {len(spec_names)}개와 '
            f'QTY 열 {len(qty_cols)}개가 일치하지 않습니다.'
        )

    if len(recognized_parts) < 3:
        errors.append(
            f'PART NO 인식 행이 너무 적습니다: '
            f'{len(recognized_parts)}개'
        )

    if data_row_count >= 5:
        ratio = (
            len(recognized_parts)
            / max(1, data_row_count)
        )

        if ratio < 0.55:
            errors.append(
                f'PART NO 인식률이 낮습니다: '
                f'{len(recognized_parts)}/{data_row_count} '
                f'({ratio:.0%})'
            )

    if errors:
        raise SpecImageReadError(
            '사양표 OCR 구조 검증 실패:\n- '
            + '\n- '.join(errors)
        )


def _detect_spec_names(gray, table_bbox, qty_col_count):
    """표 위쪽 사양코드 OCR.

    여러 줄을 통으로 OCR하지 않고:
    1) 상단 영역의 수평 박스선을 찾아 행 단위 crop OCR
    2) 실패하면 sparse OCR
    순서로 처리한다.

    일반 도면 연결 규칙:
        위쪽 코드 -> 오른쪽 QTY
        아래쪽 코드 -> 왼쪽 QTY

    반환은 QTY left-to-right 순서.
    """
    x, table_y, table_w, table_h = table_bbox

    if table_y <= 5:
        return []

    top_gray = gray[:table_y, :]

    # 이진화 후 상단 수평선 검출.
    _, top_binary = cv2.threshold(
        top_gray,
        0,
        255,
        cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU,
    )

    th, tw = top_binary.shape

    horizontal = cv2.morphologyEx(
        top_binary,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (
                max(
                    25,
                    int(table_w * 0.12),
                ),
                1,
            ),
        ),
    )

    contours, _ = cv2.findContours(
        horizontal,
        cv2.RETR_EXTERNAL,
        cv2.CHAIN_APPROX_SIMPLE,
    )

    lines = []

    for cnt in contours:
        lx, ly, lw, lh = (
            cv2.boundingRect(cnt)
        )

        # 상단 사양코드 박스는 메인표보다 좁은 반복 수평선.
        if lw < table_w * 0.16:
            continue

        if lw > table_w * 0.80:
            continue

        lines.append(
            (
                lx,
                ly + lh // 2,
                lw,
            )
        )

    # x/폭 유사한 선끼리 그룹.
    groups = []

    for line in sorted(
        lines,
        key=lambda t: (
            t[0],
            t[1],
        ),
    ):
        lx, ly, lw = line
        placed = False

        for group in groups:
            gx = float(
                np.median(
                    [v[0] for v in group]
                )
            )
            gw = float(
                np.median(
                    [v[2] for v in group]
                )
            )

            if (
                abs(lx - gx)
                <= max(18, gw * 0.18)
                and abs(lw - gw)
                <= max(25, gw * 0.28)
            ):
                group.append(line)
                placed = True
                break

        if not placed:
            groups.append(
                [line]
            )

    codes_top_to_bottom = []

    if groups:
        # qty_count+1개의 수평선을 가진 그룹을 우선.
        def score(group):
            ys = _merge_positions(
                [v[1] for v in group],
                gap=6,
            )

            expected = (
                qty_col_count + 1
                if qty_col_count
                else len(ys)
            )

            return (
                -abs(
                    len(ys)
                    - expected
                ),
                len(ys),
                max(ys) if ys else 0,
            )

        best = max(
            groups,
            key=score,
        )

        ys = _merge_positions(
            [v[1] for v in best],
            gap=6,
        )

        left = int(
            round(
                np.median(
                    [v[0] for v in best]
                )
            )
        )

        right = int(
            round(
                np.median(
                    [
                        v[0] + v[2]
                        for v in best
                    ]
                )
            )
        )

        row_boxes = []

        for i in range(
            len(ys) - 1
        ):
            y1 = ys[i]
            y2 = ys[i + 1]

            if y2 - y1 < 8:
                continue

            row_boxes.append(
                (
                    left,
                    y1,
                    right,
                    y2,
                )
            )

        if (
            qty_col_count
            and len(row_boxes)
            > qty_col_count
        ):
            # 메인표에 가까운 아래쪽 행 사용.
            row_boxes = row_boxes[
                -qty_col_count:
            ]

        for x1, y1, x2, y2 in row_boxes:
            crop = top_gray[
                y1 + 3:y2 - 3,
                x1 + 5:x2 - 5,
            ]

            spec_candidates = _ocr_part_candidates(
                crop
            )

            if spec_candidates:
                codes_top_to_bottom.append(
                    spec_candidates[0]['value']
                )

    if (
        qty_col_count
        and len(codes_top_to_bottom)
        == qty_col_count
    ):
        return list(
            reversed(
                codes_top_to_bottom
            )
        )

    # fallback sparse OCR.
    data = pytesseract.image_to_data(
        top_gray,
        config=(
            '--oem 3 --psm 11 '
            '-c tessedit_char_whitelist='
            '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ-'
        ),
        output_type=Output.DICT,
        timeout=TESSERACT_TIMEOUT_SEC,
    )

    found = []

    for i, raw in enumerate(
        data.get('text', [])
    ):
        candidate = (
            _extract_part_candidate(raw)
            or _normalize_part(raw)
        )
        candidate = _normalize_part(
            candidate
        )

        if not _looks_like_part(
            candidate
        ):
            continue

        try:
            conf = float(
                data['conf'][i]
            )
        except Exception:
            conf = -1

        if conf < 8:
            continue

        cy = (
            int(data['top'][i])
            + int(data['height'][i]) // 2
        )

        found.append(
            (
                cy,
                candidate,
                conf,
            )
        )

    best = {}

    for cy, candidate, conf in found:
        if (
            candidate not in best
            or conf
            > best[candidate][1]
        ):
            best[candidate] = (
                cy,
                conf,
            )

    ordered = sorted(
        (
            (
                cy,
                candidate,
            )
            for candidate, (
                cy,
                conf,
            ) in best.items()
        ),
        key=lambda t: t[0],
    )

    codes = [
        candidate
        for cy, candidate in ordered
    ]

    if (
        qty_col_count
        and len(codes)
        > qty_col_count
    ):
        # 메인 표 가까운 아래쪽 코드.
        codes = codes[
            -qty_col_count:
        ]

    return list(
        reversed(
            codes
        )
    )


def _header_row_index(gray, xs, ys):
    """PART NO/QTY 헤더가 있는 첫 행의 index를 찾는다.

    기본적으로 table의 첫 row를 헤더로 보되, OCR로 PART/QTY가 발견되면 그 행.
    """
    if len(ys) < 2:
        return 0

    for ri in range(min(4, len(ys) - 1)):
        y1, y2 = ys[ri], ys[ri + 1]
        x1, x2 = xs[0], xs[-1]
        crop = gray[max(0, y1):y2, x1:x2]
        txt = _ocr_text(crop, psm=6).upper().replace("'", '')
        if 'PART' in txt or 'QTY' in txt or 'Q TY' in txt:
            return ri
    return 0


def _choose_part_no_column(gray, xs, ys, header_idx):
    """호환 wrapper. 실제 판단은 구조 기반 helper 사용."""
    layout = _infer_columns_structurally(
        gray,
        xs,
        ys,
        header_idx,
    )

    return layout[
        'part_no_col'
    ]


def _choose_qty_columns(
    gray,
    xs,
    ys,
    header_idx,
    part_col,
    spec_count_hint=0,
):
    """호환 wrapper. 열 폭/위치 구조로 QTY 연속 block 판단."""
    layout = _infer_columns_structurally(
        gray,
        xs,
        ys,
        header_idx,
    )

    qty_cols = list(
        layout['qty_cols']
    )

    if (
        spec_count_hint
        and len(qty_cols)
        > spec_count_hint
    ):
        # QTY는 오른쪽 끝 연속 block이므로 끝쪽 사용.
        qty_cols = qty_cols[
            -spec_count_hint:
        ]

    return qty_cols


def _qty_inner_roi(x1, y1, x2, y2):
    """QTY 셀 테두리/연결선을 버린 내부 ROI.

    CAD 표에서는 테두리 바로 옆 선을 잉크로 오인하기 쉬우므로
    좌우 약 12%, 상하 약 15%를 제거한다.
    """
    width = max(1, x2 - x1)
    height = max(1, y2 - y1)

    mx = max(
        4,
        int(width * 0.12),
    )
    my = max(
        4,
        int(height * 0.15),
    )

    return (
        x1 + mx,
        y1 + my,
        x2 - mx,
        y2 - my,
    )


def _cell_has_ink(binary, x1, y1, x2, y2):
    ix1, iy1, ix2, iy2 = _qty_inner_roi(
        x1, y1, x2, y2
    )

    crop = binary[
        max(0, iy1):max(0, iy2),
        max(0, ix1):max(0, ix2),
    ]

    if crop.size == 0:
        return False, 0.0

    ratio = float(
        (crop > 0).mean()
    )

    # 실제 '01'은 CAD 캡처에서 대략 0.1 이상이지만,
    # 약한 캡처까지 고려해 0.025부터 글자 후보로 본다.
    return ratio > 0.025, ratio


def _read_qty_cell(
    gray,
    binary,
    x1,
    y1,
    x2,
    y2,
):
    """QTY 셀 - 빈 셀은 OpenCV, 글자 셀만 OCR 1회.

    기존 버전의 가장 큰 속도 병목이 QTY 셀별 반복 Tesseract 호출이었다.
    """
    has_ink, ratio = _cell_has_ink(
        binary,
        x1,
        y1,
        x2,
        y2,
    )

    if not has_ink:
        return 0, False

    ix1, iy1, ix2, iy2 = _qty_inner_roi(
        x1,
        y1,
        x2,
        y2,
    )

    crop = gray[
        max(0, iy1):max(0, iy2),
        max(0, ix1):max(0, ix2),
    ]

    if crop.size == 0:
        return 0, False

    # 작은 QTY 글자만 2배 확대하고 OCR 한 번.
    try:
        crop = cv2.resize(
            crop,
            None,
            fx=2.0,
            fy=2.0,
            interpolation=cv2.INTER_CUBIC,
        )
    except Exception:
        pass

    txt = _ocr_text(
        crop,
        psm=7,
        whitelist='0123456789OIl',
    )

    cleaned = (
        txt.upper()
        .replace('O', '0')
        .replace('I', '1')
        .replace('L', '1')
    )

    digits = ''.join(
        ch
        for ch in cleaned
        if ch.isdigit()
    )

    if digits:
        try:
            qty = int(digits)
        except ValueError:
            qty = None

        if (
            qty is not None
            and 0 <= qty <= 99
        ):
            return qty, False

    # 잉크는 명확하지만 숫자 OCR만 실패한 경우.
    # 기존 사양표의 01 표기에서는 1로 보완하며 warning을 남긴다.
    return 1, True



def _nearest_interval(value, boundaries):
    """value가 들어가는 boundaries 구간 index."""
    for i in range(len(boundaries) - 1):
        if boundaries[i] <= value <= boundaries[i + 1]:
            return i
    return None


def _batch_part_candidates(
    gray,
    xs,
    ys,
    part_col,
    row_start,
):
    """PART NO 열 전체를 소수의 Tesseract 호출로 OCR한다.

    셀마다 subprocess를 실행하지 않고:
      전체 PART NO 열 crop
      -> 표 가로선 제거
      -> PSM 6 / PSM 4
      -> OCR token의 y좌표를 실제 행에 매핑

    반환:
      data row별 candidate list
    """
    row_count = (
        len(ys)
        - 1
        - row_start
    )

    candidates_by_row = [
        []
        for _ in range(row_count)
    ]

    if row_count <= 0:
        return candidates_by_row

    x1 = xs[part_col]
    x2 = xs[part_col + 1]
    y1 = ys[row_start]
    y2 = ys[-1]

    crop = gray[
        y1:y2,
        x1:x2,
    ].copy()

    if crop.size == 0:
        return candidates_by_row

    # 표 테두리를 흰색으로 지워 글자와 분리.
    crop[:, :6] = 255
    crop[:, -6:] = 255

    # 모든 행 경계 가로선을 제거.
    for yy in ys[row_start:]:
        ry = yy - y1

        cv2.rectangle(
            crop,
            (
                0,
                max(0, ry - 4),
            ),
            (
                crop.shape[1] - 1,
                min(
                    crop.shape[0] - 1,
                    ry + 4,
                ),
            ),
            255,
            -1,
        )

    # 전체 열 OCR은 원본 + 1.5배 두 크기만 사용.
    passes = [
        (
            'orig_psm6',
            crop,
            6,
            12,
        ),
        (
            'orig_psm4',
            crop,
            4,
            10,
        ),
    ]

    try:
        scale15 = cv2.resize(
            crop,
            None,
            fx=1.5,
            fy=1.5,
            interpolation=cv2.INTER_CUBIC,
        )

        passes.extend([
            (
                'scale15_psm6',
                scale15,
                6,
                8,
            ),
            (
                'scale15_psm4',
                scale15,
                4,
                7,
            ),
        ])
    except Exception:
        pass

    whitelist = (
        '0123456789'
        'ABCDEFGHIJKLMNOPQRSTUVWXYZ-'
    )

    for pass_name, image, psm, pass_bonus in passes:
        scale_y = (
            image.shape[0]
            / crop.shape[0]
        )
        scale_x = (
            image.shape[1]
            / crop.shape[1]
        )

        try:
            data = pytesseract.image_to_data(
                image,
                config=(
                    f'--oem 3 --psm {psm} '
                    '-c tessedit_char_whitelist='
                    + whitelist
                ),
                output_type=Output.DICT,
                timeout=TESSERACT_TIMEOUT_SEC,
            )
        except Exception:
            continue

        # 한 행이 여러 token으로 나뉘어도 다시 합친다.
        row_tokens = {
            i: []
            for i in range(row_count)
        }

        for i, raw in enumerate(
            data.get(
                'text',
                [],
            )
        ):
            raw = (
                raw or ''
            ).strip()

            if not raw:
                continue

            try:
                conf = float(
                    data['conf'][i]
                )
            except Exception:
                conf = 0.0

            # 지나치게 낮은 confidence도 CAD 폰트에서는 정답일 수 있어
            # 완전 음수만 제외.
            if conf < 0:
                continue

            tx = int(
                data['left'][i]
            )
            ty = int(
                data['top'][i]
            )
            tw = int(
                data['width'][i]
            )
            th = int(
                data['height'][i]
            )

            cy_local = (
                ty
                + th / 2
            ) / scale_y

            cy_global = (
                y1
                + cy_local
            )

            absolute_row = _nearest_interval(
                cy_global,
                ys,
            )

            if absolute_row is None:
                continue

            data_index = (
                absolute_row
                - row_start
            )

            if not (
                0
                <= data_index
                < row_count
            ):
                continue

            row_tokens[data_index].append(
                (
                    tx / scale_x,
                    raw,
                    conf,
                )
            )

        for data_index, tokens in row_tokens.items():
            if not tokens:
                continue

            tokens.sort(
                key=lambda item: item[0]
            )

            raw = ''.join(
                token
                for x, token, conf
                in tokens
            )

            raw_clean = _clean_ocr_token(
                raw
            ).strip('-')

            if not raw_clean:
                continue

            if '-' in raw_clean:
                parsed = _parse_hyphen_candidates(
                    raw_clean
                )
            else:
                parsed = _parse_plain_candidates(
                    raw_clean
                )

            if not parsed:
                continue

            avg_conf = (
                sum(
                    conf
                    for x, token, conf
                    in tokens
                )
                / len(tokens)
            )

            for value, parse_cost in parsed[:16]:
                score = (
                    _raw_candidate_quality(
                        raw_clean,
                        value,
                    )
                    + pass_bonus
                    + max(
                        0.0,
                        min(
                            avg_conf,
                            100.0,
                        )
                    ) * 0.10
                    - parse_cost * 3
                )

                candidates_by_row[
                    data_index
                ].append({
                    'value': value,
                    'score': score,
                    'count': 1,
                    'raws': [
                        raw_clean
                    ],
                    'source': pass_name,
                })

    # row별 같은 후보 병합.
    for row_index in range(
        row_count
    ):
        grouped = {}

        for item in candidates_by_row[
            row_index
        ]:
            value = item[
                'value'
            ]

            entry = grouped.setdefault(
                value,
                {
                    'value': value,
                    'score': -999,
                    'count': 0,
                    'raws': [],
                },
            )

            entry['score'] = max(
                entry['score'],
                item['score'],
            )
            entry['count'] += 1
            entry['raws'].extend(
                item.get(
                    'raws',
                    [],
                )
            )

        combined = []

        for entry in grouped.values():
            # 여러 global pass에서 반복되면 강한 보너스.
            entry['score'] += min(
                entry['count'],
                4,
            ) * 3

            combined.append(
                entry
            )

        combined.sort(
            key=lambda item: (
                item['score'],
                item['count'],
            ),
            reverse=True,
        )

        candidates_by_row[
            row_index
        ] = combined

    # -----------------------------------------------------------
    # 선택적 정밀 OCR
    # -----------------------------------------------------------
    # Batch OCR의 최고 점수가 낮은 행만 셀 단위 OCR을 추가한다.
    # 모든 행을 다시 OCR하지 않으므로 속도 손실을 제한한다.
    REFINE_SCORE = 112.0

    for data_index in range(
        row_count
    ):
        current = candidates_by_row[
            data_index
        ]

        need_refine = (
            not current
            or current[0]['score']
            < REFINE_SCORE
        )

        if not need_refine:
            continue

        ri = (
            row_start
            + data_index
        )

        py1 = ys[ri]
        py2 = ys[ri + 1]

        part_crop = gray[
            py1 + 2:py2 - 2,
            xs[part_col] + 2:
            xs[part_col + 1] - 2,
        ]

        precise = _ocr_part_candidates(
            part_crop
        )

        if not precise:
            continue

        # Batch + 정밀 후보를 합치고 같은 값은 반복 보너스.
        merged = {}

        for item in (
            current
            + precise
        ):
            value = item[
                'value'
            ]

            entry = merged.setdefault(
                value,
                {
                    'value': value,
                    'score': -999,
                    'count': 0,
                    'raws': [],
                    'verbatim': False,
                },
            )

            entry['score'] = max(
                entry['score'],
                item.get(
                    'score',
                    0,
                ),
            )

            entry['count'] += max(
                1,
                item.get(
                    'count',
                    1,
                ),
            )

            # 정밀 후보 쪽에만 붙어 있는 verbatim 표시(엔진이 원문 그대로
            # 고신뢰로 읽음)를 여기서 잃어버리면 안 된다 - 잃어버리면
            # _context_score_candidate의 구조 벌점 면제가 안 걸린다.
            entry['verbatim'] = (
                entry['verbatim']
                or item.get('verbatim', False)
            )

            entry['raws'].extend(
                item.get(
                    'raws',
                    [],
                )
            )

        combined = []

        for entry in merged.values():
            entry['score'] += min(
                entry['count'],
                6,
            ) * 2

            combined.append(
                entry
            )

        combined.sort(
            key=lambda item: (
                item['score'],
                item['count'],
            ),
            reverse=True,
        )

        candidates_by_row[
            data_index
        ] = combined

    return candidates_by_row



def _normalize_qty_text(raw: str):
    """QTY OCR 문자열을 실제 정수로 변환.

    지원:
      01 -> 1
      02 -> 2
      ...
      99 -> 99

    OCR 혼동:
      O -> 0
      I/L -> 1
      S -> 5
      B -> 8

    숫자가 3자리 이상 붙으면 잘못 합쳐진 token일 가능성이 높으므로
    바로 확정하지 않는다.
    """
    if not raw:
        return None

    cleaned = (
        str(raw)
        .upper()
        .replace('O', '0')
        .replace('I', '1')
        .replace('L', '1')
        .replace('S', '5')
        .replace('B', '8')
    )

    digits = ''.join(
        ch
        for ch in cleaned
        if ch.isdigit()
    )

    if not digits:
        return None

    # 사양표 QTY는 기본 1~2자리 수량을 대상으로 한다.
    # "01"은 1, "05"는 5.
    if len(digits) > 2:
        return None

    try:
        qty = int(digits)
    except ValueError:
        return None

    if 0 <= qty <= 99:
        return qty

    return None


def _qty_cell_inner_crop(
    gray,
    x1,
    y1,
    x2,
    y2,
):
    """표선 영향을 줄인 QTY 셀 내부 crop."""
    width = max(
        1,
        x2 - x1,
    )
    height = max(
        1,
        y2 - y1,
    )

    # 연결선/테두리가 붙는 가장자리 제거.
    mx = max(
        5,
        int(
            width * 0.15
        ),
    )
    my = max(
        4,
        int(
            height * 0.14
        ),
    )

    ix1 = min(
        x2,
        x1 + mx,
    )
    ix2 = max(
        x1,
        x2 - mx,
    )
    iy1 = min(
        y2,
        y1 + my,
    )
    iy2 = max(
        y1,
        y2 - my,
    )

    crop = gray[
        iy1:iy2,
        ix1:ix2,
    ]

    return crop


def _ocr_unresolved_qty_cells(
    gray,
    xs,
    ys,
    qty_cols,
    row_start,
    unresolved_cells,
):
    """미해결 QTY 셀들을 contact sheet 하나로 합쳐 OCR한다.

    셀별로 Tesseract subprocess를 실행하면 느리므로,
    필요한 셀만 세로로 쌓아서 전체를 2회 이하 OCR한다.

    반환:
      {(data_row, qty_index): qty}
    """
    if not unresolved_cells:
        return {}

    prepared = []

    max_width = 0
    total_height = 0
    gap = 18

    for data_row, qty_index in unresolved_cells:
        ri = (
            row_start
            + data_row
        )
        ci = qty_cols[
            qty_index
        ]

        crop = _qty_cell_inner_crop(
            gray,
            xs[ci],
            ys[ri],
            xs[ci + 1],
            ys[ri + 1],
        )

        if (
            crop is None
            or crop.size == 0
        ):
            continue

        # 작은 숫자를 위해 2.2배 확대.
        try:
            crop = cv2.resize(
                crop,
                None,
                fx=2.2,
                fy=2.2,
                interpolation=cv2.INTER_CUBIC,
            )
        except Exception:
            pass

        # Otsu로 CAD 숫자 대비 강화.
        try:
            _, crop = cv2.threshold(
                crop,
                0,
                255,
                cv2.THRESH_BINARY
                + cv2.THRESH_OTSU,
            )
        except Exception:
            pass

        h, w = crop.shape[:2]

        prepared.append({
            'cell': (
                data_row,
                qty_index,
            ),
            'crop': crop,
            'height': h,
            'width': w,
        })

        max_width = max(
            max_width,
            w,
        )
        total_height += (
            h
            + gap
        )

    if not prepared:
        return {}

    sheet_width = max(
        160,
        max_width + 50,
    )
    sheet_height = max(
        50,
        total_height,
    )

    sheet = np.full(
        (
            sheet_height,
            sheet_width,
        ),
        255,
        dtype=np.uint8,
    )

    bands = []
    cursor_y = 0

    for item in prepared:
        crop = item[
            'crop'
        ]
        h, w = crop.shape[:2]

        x = 20
        y = cursor_y

        sheet[
            y:y + h,
            x:x + w,
        ] = crop

        bands.append({
            'cell': item[
                'cell'
            ],
            'y1': y,
            'y2': y + h,
        })

        cursor_y += (
            h
            + gap
        )

    found = {}

    # psm6 + psm11 두 번만 전체 contact sheet에 수행.
    for psm in (
        6,
        11,
    ):
        try:
            data = pytesseract.image_to_data(
                sheet,
                config=(
                    f'--oem 3 --psm {psm} '
                    '-c tessedit_char_whitelist='
                    '0123456789OILSB'
                ),
                output_type=Output.DICT,
                timeout=TESSERACT_TIMEOUT_SEC,
            )
        except Exception:
            continue

        candidates = {}

        for i, raw in enumerate(
            data.get(
                'text',
                [],
            )
        ):
            qty = _normalize_qty_text(
                raw
            )

            if qty is None:
                continue

            try:
                top = int(
                    data['top'][i]
                )
                height = int(
                    data['height'][i]
                )
                conf = float(
                    data['conf'][i]
                )
            except Exception:
                continue

            cy = (
                top
                + height / 2
            )

            target = None

            for band in bands:
                if (
                    band['y1'] - 4
                    <= cy
                    <= band['y2'] + 4
                ):
                    target = band[
                        'cell'
                    ]
                    break

            if target is None:
                continue

            candidates.setdefault(
                target,
                [],
            ).append(
                (
                    qty,
                    conf,
                )
            )

        for cell, values in candidates.items():
            # 수량값 다수결, 동률이면 confidence 합이 큰 값.
            summary = {}

            for qty, conf in values:
                info = summary.setdefault(
                    qty,
                    {
                        'count': 0,
                        'conf': 0.0,
                    },
                )

                info['count'] += 1
                info['conf'] += max(
                    0.0,
                    conf,
                )

            best_qty = max(
                summary,
                key=lambda qty: (
                    summary[qty][
                        'count'
                    ],
                    summary[qty][
                        'conf'
                    ],
                ),
            )

            # 서로 다른 pass에서 같은 결과가 반복되면 덮어써도 안전.
            found[
                cell
            ] = best_qty

    return found


def _ocr_qty_cell_precise(gray, x1, y1, x2, y2):
    """QTY 셀 하나를 크게 확대해 여러 PSM으로 읽고 다수결. 실패하면 None.

    batch(전체 영역 한 번에)로는 '02' 같은 두 자리 수량을 놓치는 경우가
    있어서, 미확정 셀만 이렇게 개별로 다시 읽는다. 여러 PSM이 서로 다른
    값을 내면 가장 많이 나온 값을 쓰고, 전부 실패하면 None(미확정)이다 -
    억지로 1로 찍지 않는다.
    """
    # 셀 테두리만 살짝 걷어낸 '셀 전체'를 쓴다. _qty_inner_roi처럼 좌우
    # 12%/상하 15%를 잘라내면 숫자 일부가 같이 잘려서 오히려 엉뚱한 값이
    # 나온다(실측: 그렇게 했더니 02가 0이나 7로 읽혔다).
    crop = gray[
        max(0, y1 + 2):max(0, y2 - 2),
        max(0, x1 + 2):max(0, x2 - 2),
    ]

    if crop.size == 0:
        return None

    try:
        crop = cv2.resize(
            crop,
            None,
            fx=3.0,
            fy=3.0,
            interpolation=cv2.INTER_CUBIC,
        )
    except Exception:
        return None

    counts = {}

    for psm in (6, 7, 8, 10):
        qty = _normalize_qty_text(
            _ocr_text(
                crop,
                psm=psm,
                whitelist='0123456789OILSB',
            )
        )

        if qty is None:
            continue

        counts[qty] = counts.get(qty, 0) + 1

    if counts:
        best = max(
            counts,
            key=lambda value: counts[value],
        )

        # PSM 하나만 읽어낸 값은 믿지 않는다 - 작은 셀에서는 한 PSM이 잡음을
        # 숫자로 읽는 경우가 있다(실측: 7이 그렇게 나왔다). 최소 두 개가
        # 같은 값이어야 확정한다.
        if counts[best] >= 2:
            return best

    # Tesseract가 이 셀을 아예 못 읽는 경우가 있다 - 실측으로 같은 행의
    # '02' 여덟 칸 중 한 칸만 PSM 6/7/8/10/13 전부 빈 문자열이었다.
    # 그럴 때 Paddle은 같은 셀을 '02'로 신뢰도 0.97에 읽었다. Tesseract가
    # 확정하지 못했을 때만 Paddle을 폴백으로 쓴다.
    for raw, confidence in _paddle_text_candidates(crop):
        try:
            if float(confidence) < 0.90:
                continue
        except Exception:
            continue

        qty = _normalize_qty_text(raw)

        if qty:
            return qty

    return None


def _batch_qty_values(
    gray,
    binary,
    xs,
    ys,
    qty_cols,
    row_start,
):
    """QTY block 전체 OCR.

    v9:
    - 01~99 실제 값 지원
    - 전체 QTY 영역 OCR 여러 pass
    - 애매한 잉크 셀만 contact-sheet 재OCR
    - OCR 실패를 무조건 1로 확정하지 않음

    반환:
      matrix: int 또는 None
      unresolved: 최종적으로 숫자 확정 실패한 셀 집합
    """
    row_count = (
        len(ys)
        - 1
        - row_start
    )

    qty_count = len(
        qty_cols
    )

    matrix = [
        [0] * qty_count
        for _ in range(
            row_count
        )
    ]

    if (
        row_count <= 0
        or qty_count <= 0
    ):
        return (
            matrix,
            set(),
        )

    qx1 = xs[
        qty_cols[0]
    ]
    qx2 = xs[
        qty_cols[-1]
        + 1
    ]

    y1 = ys[
        row_start
    ]
    y2 = ys[-1]

    crop = gray[
        y1:y2,
        qx1:qx2,
    ].copy()

    if crop.size == 0:
        return (
            matrix,
            set(),
        )

    # -----------------------------------------------
    # Grid 제거
    # -----------------------------------------------
    for xline in (
        [
            xs[c]
            for c in qty_cols
        ]
        + [
            xs[
                qty_cols[-1]
                + 1
            ]
        ]
    ):
        rx = (
            xline
            - qx1
        )

        cv2.rectangle(
            crop,
            (
                max(
                    0,
                    rx - 4,
                ),
                0,
            ),
            (
                min(
                    crop.shape[1]
                    - 1,
                    rx + 4,
                ),
                crop.shape[0]
                - 1,
            ),
            255,
            -1,
        )

    for yline in ys[
        row_start:
    ]:
        ry = (
            yline
            - y1
        )

        cv2.rectangle(
            crop,
            (
                0,
                max(
                    0,
                    ry - 4,
                ),
            ),
            (
                crop.shape[1]
                - 1,
                min(
                    crop.shape[0]
                    - 1,
                    ry + 4,
                ),
            ),
            255,
            -1,
        )

    # -----------------------------------------------
    # Batch OCR 후보 수집
    # -----------------------------------------------
    cell_candidates = {}

    passes = [
        (
            crop,
            6,
            1.0,
        ),
        (
            crop,
            11,
            1.0,
        ),
    ]

    # 확대 pass 하나 추가.
    try:
        enlarged = cv2.resize(
            crop,
            None,
            fx=1.5,
            fy=1.5,
            interpolation=cv2.INTER_CUBIC,
        )

        passes.append(
            (
                enlarged,
                11,
                1.5,
            )
        )
    except Exception:
        pass

    for image, psm, scale in passes:
        try:
            data = pytesseract.image_to_data(
                image,
                config=(
                    f'--oem 3 --psm {psm} '
                    '-c tessedit_char_whitelist='
                    '0123456789OILSB'
                ),
                output_type=Output.DICT,
                timeout=TESSERACT_TIMEOUT_SEC,
            )
        except Exception:
            continue

        for i, raw in enumerate(
            data.get(
                'text',
                [],
            )
        ):
            qty = _normalize_qty_text(
                raw
            )

            if qty is None:
                continue

            try:
                tx = int(
                    data['left'][i]
                ) / scale
                ty = int(
                    data['top'][i]
                ) / scale
                tw = int(
                    data['width'][i]
                ) / scale
                th = int(
                    data['height'][i]
                ) / scale
                conf = float(
                    data['conf'][i]
                )
            except Exception:
                continue

            cx_global = (
                qx1
                + tx
                + tw / 2
            )
            cy_global = (
                y1
                + ty
                + th / 2
            )

            absolute_row = _nearest_interval(
                cy_global,
                ys,
            )

            if absolute_row is None:
                continue

            data_row = (
                absolute_row
                - row_start
            )

            if not (
                0
                <= data_row
                < row_count
            ):
                continue

            qty_index = None

            for qi, ci in enumerate(
                qty_cols
            ):
                # 가운데 영역에 들어온 token만 해당 셀로 인정.
                cell_left = xs[
                    ci
                ]
                cell_right = xs[
                    ci + 1
                ]

                if (
                    cell_left
                    <= cx_global
                    <= cell_right
                ):
                    qty_index = qi
                    break

            if qty_index is None:
                continue

            key = (
                data_row,
                qty_index,
            )

            cell_candidates.setdefault(
                key,
                [],
            ).append(
                (
                    qty,
                    conf,
                )
            )

    # -----------------------------------------------
    # 각 셀 batch 후보 확정
    # -----------------------------------------------
    recognized = set()

    for key, candidates in cell_candidates.items():
        summary = {}

        for qty, conf in candidates:
            info = summary.setdefault(
                qty,
                {
                    'count': 0,
                    'conf': 0.0,
                },
            )

            info['count'] += 1
            info['conf'] += max(
                0.0,
                conf,
            )

        best_qty = max(
            summary,
            key=lambda qty: (
                summary[qty][
                    'count'
                ],
                summary[qty][
                    'conf'
                ],
            ),
        )

        data_row, qty_index = key

        # 이 표 형식에서 수량 0은 "빈 칸"으로만 표기된다 - 실제로 0이라고
        # 적힌 셀은 없다(값은 항상 01, 02 ... 표기). 따라서 잉크가 뚜렷한
        # 셀에서 batch OCR이 0을 내놨다면 그건 '01'의 앞글자 O만 읽고
        # 뒤 숫자를 놓친 오독이다(실제로 겪음 - 71110 사양표에서 정답 1인
        # 칸 4개가 이렇게 0으로 확정돼 버렸고, '확정됨'으로 표시되는 바람에
        # 아래 잉크 기반 재OCR 안전망도 건너뛰었다).
        # 이런 셀은 확정하지 않고 아래 재OCR/미확정 경로로 넘긴다.
        ri = row_start + data_row
        ci = qty_cols[qty_index]
        has_ink, _ratio = _cell_has_ink(
            binary,
            xs[ci],
            ys[ri],
            xs[ci + 1],
            ys[ri + 1],
        )

        if best_qty == 0:
            if has_ink:
                continue
        elif has_ink:
            # batch는 여러 셀을 한 장(contact sheet)에 모아 한 번에 읽는
            # 방식이라 두 자리 수량을 앞자리만 보고 놓치는 경우가 있다
            # (실측: '02'인 칸을 1로 확정했다). 잉크가 있는 칸은 그 셀만
            # 크게 확대해 여러 PSM으로 다시 읽어보고, 두 개 이상이 같은
            # 값으로 일치하면 그쪽을 더 믿는다.
            precise = _ocr_qty_cell_precise(
                gray,
                xs[ci],
                ys[ri],
                xs[ci + 1],
                ys[ri + 1],
            )

            # precise가 0을 내놓으면 무시한다 - 잉크가 있는 칸은 0일 수
            # 없다(빈 칸으로 표기되므로). 0을 그대로 받으면 멀쩡히 1로
            # 읽힌 칸이 0으로 지워진다(실측: 84195-CW000이 그렇게 깨졌다).
            if precise:
                best_qty = precise

        matrix[
            data_row
        ][
            qty_index
        ] = best_qty

        recognized.add(
            key
        )

    # -----------------------------------------------
    # 실제 잉크가 있는데 batch OCR이 못 읽은 셀만 재OCR
    # -----------------------------------------------
    unresolved_ink = []

    for data_row in range(
        row_count
    ):
        ri = (
            row_start
            + data_row
        )

        for qi, ci in enumerate(
            qty_cols
        ):
            key = (
                data_row,
                qi,
            )

            if key in recognized:
                continue

            has_ink, ratio = _cell_has_ink(
                binary,
                xs[ci],
                ys[ri],
                xs[ci + 1],
                ys[ri + 1],
            )

            if has_ink:
                unresolved_ink.append(
                    key
                )

    refined = _ocr_unresolved_qty_cells(
        gray,
        xs,
        ys,
        qty_cols,
        row_start,
        unresolved_ink,
    )

    for key, qty in refined.items():
        data_row, qty_index = key

        # 여기 오는 셀은 전부 "잉크가 뚜렷한데 batch OCR이 못 읽은" 셀이다.
        # 그런 셀의 재OCR 결과가 0이면 값이 0인 게 아니라 여전히 못 읽은
        # 것이다(빈 칸은 애초에 잉크가 없어서 이 목록에 못 들어온다).
        # 확정하지 말고 아래 잉크 비율 판정으로 넘긴다.
        if not qty:
            continue

        matrix[
            data_row
        ][
            qty_index
        ] = qty

        recognized.add(
            key
        )

    # -----------------------------------------------
    # 그래도 잉크는 있는데 숫자가 확정 안 된 셀.
    #
    # 여기서 무조건 1로 찍는 건 금지다(예전 버전이 그랬다). 대신 같은 표
    # 안에서 "확실히 읽힌 셀들의 잉크 비율"과 대조한다 - 같은 표는 글꼴/
    # 크기/표기가 같아서 같은 값이면 잉크량이 거의 같다(실측: 값 1인 셀들이
    # 0.178~0.188로 모여 있었고, 못 읽은 셀들도 0.180~0.187로 완전히 같은
    # 분포였다). 읽힌 셀들의 분포와 뚜렷하게 맞고 그 값이 하나로만
    # 좁혀질 때만 그 값으로 확정하고, 아니면 None(미확정)으로 남긴다.
    # 즉 추측이 아니라 같은 표 안의 근거로 판정한다.
    # -----------------------------------------------
    unresolved = set()

    # 확실히 읽힌 셀들의 값별 잉크 비율 수집.
    ratio_by_qty = {}

    for key in recognized:
        data_row, qty_index = key
        value = matrix[data_row][qty_index]

        if not value:
            continue   # 빈 칸(0)은 잉크가 없으니 비교 기준이 못 된다

        ri = row_start + data_row
        ci = qty_cols[qty_index]
        has_ink, ratio = _cell_has_ink(
            binary,
            xs[ci],
            ys[ri],
            xs[ci + 1],
            ys[ri + 1],
        )

        if has_ink:
            ratio_by_qty.setdefault(value, []).append(ratio)

    def _infer_qty_from_ink(ratio):
        """잉크 비율이 어느 값의 분포와 뚜렷이 맞는지. 애매하면 None."""
        matched = []

        for value, ratios in ratio_by_qty.items():
            lo, hi = min(ratios), max(ratios)
            # 표본이 좁을 수 있으니 ±20% 여유를 준다.
            margin = max(0.02, (hi - lo) * 0.5, hi * 0.20)
            if (lo - margin) <= ratio <= (hi + margin):
                matched.append(value)

        if len(matched) == 1:
            return matched[0]
        return None   # 후보가 없거나 여럿 - 확정하지 않는다

    for key in unresolved_ink:
        if key in recognized:
            continue

        data_row, qty_index = key

        ri = row_start + data_row
        ci = qty_cols[qty_index]

        # 1순위: 이 셀만 크게 확대해서 여러 PSM으로 직접 읽어본다.
        # 잉크 비율 추론보다 항상 이걸 먼저 해야 한다 - 실제로 '02'가
        # 여덟 칸 전부 들어있는 행에서, batch OCR이 놓친 뒤 잉크 비율만
        # 보고 '01' 분포와 비슷하다는 이유로 전부 1로 확정돼 버렸다
        # (64200 사양표 84199-N9000 행). 셀 단위로 크게 키워 읽으면
        # 같은 셀이 여러 PSM에서 일관되게 '02'로 읽힌다.
        inferred = _ocr_qty_cell_precise(
            gray,
            xs[ci],
            ys[ri],
            xs[ci + 1],
            ys[ri + 1],
        )

        # 2순위: 그래도 못 읽으면 같은 표에서 확실히 읽힌 셀들의 잉크
        # 비율 분포와 대조한다.
        # precise가 0을 냈어도 "못 읽음"으로 보고 다음 단계로 넘긴다
        # (잉크가 있는 칸은 0일 수 없다). is None만 보면 0에서 멈춰버려
        # 아래 잉크 비율 대조를 건너뛴다.
        if not inferred and ratio_by_qty:
            _has_ink, ratio = _cell_has_ink(
                binary,
                xs[ci],
                ys[ri],
                xs[ci + 1],
                ys[ri + 1],
            )
            inferred = _infer_qty_from_ink(ratio)

        # 0은 확정으로 받지 않는다. 여기 오는 셀은 전부 "잉크가 뚜렷한"
        # 셀인데(빈 칸은 애초에 unresolved_ink에 안 들어온다), 재판독이
        # 0을 내놨다면 값이 0인 게 아니라 여전히 못 읽은 것이다.
        # 이걸 그대로 확정하는 바람에 잉크가 멀쩡히 있는 칸이 0으로
        # 굳어버렸다(실측: 71610 사양표의 71616-XF000 행이 전부 0,
        # 71650-XC000의 다섯 번째 칸이 0).
        if inferred:
            matrix[
                data_row
            ][
                qty_index
            ] = inferred

            recognized.add(
                key
            )
            continue

        matrix[
            data_row
        ][
            qty_index
        ] = None

        unresolved.add(
            key
        )

    return (
        matrix,
        unresolved,
    )


def _repair_spec_group(spec_names):
    """상단 사양코드끼리 별도로 패턴을 학습해 보정한다.

    PART NO와 SPEC은 앞자리 규칙이 다를 수 있으므로 서로의 숫자 prefix를
    강제로 공유하지 않는다.
    """
    if not spec_names:
        return [], {}

    candidate_lists = []

    for name in spec_names:
        clean = _clean_ocr_token(
            name
        )

        parsed = (
            _parse_hyphen_candidates(
                clean
            )
            if '-' in clean
            else _parse_plain_candidates(
                clean
            )
        )

        candidates = []

        for value, cost in parsed[:24]:
            candidates.append({
                'value': value,
                'score': 100 - cost * 3,
                'count': 1,
                'raws': [clean],
            })

        normalized = _normalize_part(
            clean
        )

        if (
            normalized
            and _looks_like_part(
                normalized
            )
        ):
            candidates.append({
                'value': normalized,
                'score': 105,
                'count': 1,
                'raws': [clean],
            })

        # 같은 value 병합
        grouped = {}

        for item in candidates:
            value = item['value']
            entry = grouped.setdefault(
                value,
                {
                    'value': value,
                    'score': -999,
                    'count': 0,
                    'raws': [],
                },
            )
            entry['score'] = max(
                entry['score'],
                item['score'],
            )
            entry['count'] += 1
            entry['raws'].extend(
                item['raws']
            )

        merged = list(
            grouped.values()
        )
        merged.sort(
            key=lambda item: (
                item['score'],
                item['count'],
            ),
            reverse=True,
        )
        candidate_lists.append(
            merged
        )

    pattern = _learn_table_pattern(
        candidate_lists
    )

    repaired = []

    for candidates in candidate_lists:
        if not candidates:
            repaired.append('')
            continue

        ranked = sorted(
            candidates,
            key=lambda item: (
                _context_score_candidate(
                    item,
                    pattern,
                ),
                item['score'],
            ),
            reverse=True,
        )

        value = ranked[0][
            'value'
        ]

        repaired.append(
            _repair_candidate_with_pattern(
                value,
                pattern,
            )
        )

    return repaired, pattern


def _read_spec_image_impl(image_path: str, known_part_numbers=None) -> OCRImageResult:
    """known_part_numbers: IGES 추출로 이미 알고 있는 실제 판넬 품번 집합.
    주면 PART NO 결과를 이 후보군에 맞춰 보정한다(_correct_part_number).
    안 주면 기존과 동일하게 OCR 결과를 그대로 쓴다."""
    ok, desc = check_tesseract()
    if not ok:
        raise SpecImageReadError(
            'Tesseract OCR을 실행할 수 없습니다. '
            'Tesseract 본체를 설치하거나 TESSERACT_CMD를 지정하세요.\n'
            + desc
        )

    result = OCRImageResult(image_path=os.path.abspath(image_path))

    img = _read_image(image_path)
    upscaled, gray, binary = _upscale_and_binarize(img)
    grid = _detect_grid(binary)

    bbox = _find_main_table_bbox(grid)
    if bbox is None:
        raise SpecImageReadError(
            f'메인 사양표 격자를 찾지 못했습니다: {os.path.basename(image_path)}'
        )
    result.table_bbox = bbox

    xs, ys = _line_positions_in_table(grid, bbox)
    if len(xs) < 4 or len(ys) < 3:
        raise SpecImageReadError(
            f'표의 행/열 선을 충분히 찾지 못했습니다 '
            f'(세로 {len(xs)}, 가로 {len(ys)}): {os.path.basename(image_path)}'
        )

    header_idx = _header_row_index(
        gray,
        xs,
        ys,
    )

    layout = _infer_columns_structurally(
        gray,
        xs,
        ys,
        header_idx,
    )

    part_col = layout[
        'part_no_col'
    ]

    qty_cols = list(
        layout[
            'qty_cols'
        ]
    )

    if not qty_cols:
        raise SpecImageReadError(
            f'QTY 열을 찾지 못했습니다: {os.path.basename(image_path)}'
        )

    spec_names = _detect_spec_names(
        gray,
        bbox,
        len(qty_cols),
    )

    if not spec_names:
        raise SpecImageReadError(
            f'표 위쪽 사양품번을 읽지 못했습니다: {os.path.basename(image_path)}'
        )

    # 예전처럼 min()으로 잘라서 억지로 맞추지 않는다.
    # 사양/QTY 매핑 오류는 최종 결과 전체를 바꿀 수 있으므로 중단.
    if len(spec_names) != len(qty_cols):
        raise SpecImageReadError(
            f'사양코드와 QTY 열 개수가 맞지 않습니다: '
            f'사양 {len(spec_names)}개 / QTY {len(qty_cols)}개'
        )

    result.spec_names = spec_names
    result.qty_columns = [(xs[c], xs[c+1]) for c in qty_cols]
    result.specs = {s: {} for s in spec_names}

    row_start = header_idx + 1

    data_row_count = max(
        0,
        len(ys)
        - 1
        - row_start,
    )

    # PART NO 열 전체를 batch OCR.
    candidate_lists = _batch_part_candidates(
        gray,
        xs,
        ys,
        part_col,
        row_start,
    )

    selected_parts, learned_pattern = _choose_parts_with_context(
        candidate_lists
    )

    # QTY block 전체를 batch OCR.
    qty_matrix, qty_unresolved = _batch_qty_values(
        gray,
        binary,
        xs,
        ys,
        qty_cols,
        row_start,
    )

    recognized_parts = []

    for data_index, part in enumerate(
        selected_parts
    ):
        if not part:
            continue

        # IGES에서 이미 뽑아둔 실제 판넬 품번 목록이 있으면 그 후보군에
        # 맞춰 보정한다. 이 표에는 없고 도면에는 있는 글자 혼동(0/O, 1/I,
        # 5/S 등)을 확실할 때만 되돌린다 - 애매하면 손대지 않는다.
        corrected, ocr_raw = _correct_part_number(
            part,
            known_part_numbers,
        )

        if ocr_raw is not None:
            result.warnings.append(
                f'OCR 보정: \'{ocr_raw}\' -> \'{corrected}\' (IGES 품번 후보 매칭)'
            )

        part = corrected

        recognized_parts.append(
            part
        )
        result.part_numbers.append(
            part
        )

        for qi, (
            spec,
            ci,
        ) in enumerate(
            zip(
                spec_names,
                qty_cols,
            )
        ):
            qty = (
                qty_matrix[
                    data_index
                ][
                    qi
                ]
                if (
                    data_index
                    < len(
                        qty_matrix
                    )
                )
                else 0
            )

            # 숫자를 끝까지 확정하지 못한 셀은 잘못된 수량을 넣지 않는다.
            if qty is None:
                result.warnings.append(
                    f'{part} / {spec}: '
                    'QTY 숫자를 확정하지 못했습니다.'
                )
                # 기존 spec dict는 int를 기대하므로 0을 넣되
                # unresolved 목록으로 별도 보존한다.
                result.specs[
                    spec
                ][
                    part
                ] = 0
            else:
                result.specs[
                    spec
                ][
                    part
                ] = qty

    try:
        result.learned_pattern = learned_pattern
        result.qty_unresolved = sorted(
            qty_unresolved
        )
    except Exception:
        pass

    # 상단 SPEC은 PART NO와 별도 번호군이므로 SPEC끼리 자체 패턴 학습.
    context_repaired_specs, spec_pattern = _repair_spec_group(
        spec_names
    )

    if (
        context_repaired_specs
        and context_repaired_specs
        != spec_names
    ):
        remapped_by_context = {}

        for old_spec, new_spec in zip(
            spec_names,
            context_repaired_specs,
        ):
            remapped_by_context.setdefault(
                new_spec,
                {},
            ).update(
                result.specs.get(
                    old_spec,
                    {},
                )
            )

        spec_names = context_repaired_specs
        result.spec_names = context_repaired_specs
        result.specs = remapped_by_context

    try:
        result.spec_pattern = spec_pattern
    except Exception:
        pass

    # 품번 1개도 없으면 실패로 처리.
    if not result.part_numbers:
        raise SpecImageReadError(
            f'PART NO 데이터를 한 건도 읽지 못했습니다: {os.path.basename(image_path)}'
        )

    # 구조/OCR 검증. 잘못된 사양-QTY 매핑은 결과 생성 전에 차단.
    _validate_ocr_result(
        spec_names,
        qty_cols,
        data_row_count,
        recognized_parts,
    )

    # 품번 길이 일관성 경고
    if len(result.part_numbers) >= 4:
        lengths = [
            len(p)
            for p in result.part_numbers
        ]
        median_len = int(
            round(
                np.median(
                    lengths
                )
            )
        )
        odd = [
            p
            for p in result.part_numbers
            if abs(
                len(p)
                - median_len
            ) >= 3
        ]
        if odd:
            result.warnings.append(
                '품번 길이가 다른 OCR 결과: '
                + ', '.join(odd[:5])
            )

    # 빈 사양 제거
    result.specs = {
        spec: table for spec, table in result.specs.items()
        if table
    }
    result.spec_names = list(result.specs.keys())

    return result


def read_spec_image(image_path: str, known_part_numbers=None) -> OCRImageResult:
    """사양표 이미지 한 장 -> OCRImageResult.

    Tesseract가 이미지 하나를 처리하다 멈추거나 극단적으로 느려지면
    pytesseract가 RuntimeError를 던진다(호출부마다 timeout을 걸어뒀다).
    그걸 못 잡으면 사용자에게 영어 원문 예외가 그대로 노출되므로 여기서
    잡아 명확한 한글 안내로 바꾼다. SpecImageReadError도 RuntimeError의
    서브클래스라 그대로 다시 던져 기존 메세지를 덮어쓰지 않는다.
    """
    try:
        return _read_spec_image_impl(
            image_path,
            known_part_numbers=known_part_numbers,
        )
    except SpecImageReadError:
        raise
    except RuntimeError as e:
        raise SpecImageReadError(
            f'OCR 시간 초과 또는 처리 오류: {os.path.basename(image_path)}\n'
            f'이미지를 더 선명하게 캡처하거나 다시 시도하세요. ({e})'
        ) from e


def merge_spec_results(results: List[OCRImageResult]):
    """여러 이미지의 specs 병합.

    동일 사양/동일 부품이 여러 이미지에 반복되면:
    - 값이 같으면 그대로
    - 값이 다르면 큰 값을 사용하고 warning
      (이미지 겹침 캡처 때문에 0과 1이 충돌하는 경우 1을 보존하기 위함)
    """
    merged: Dict[str, Dict[str, int]] = {}
    warnings: List[str] = []

    for result in results:
        warnings.extend(
            f'[{os.path.basename(result.image_path)}] {w}'
            for w in result.warnings
        )

        for spec, table in result.specs.items():
            dst = merged.setdefault(spec, {})
            for part, qty in table.items():
                if part not in dst:
                    dst[part] = qty
                    continue
                if dst[part] != qty:
                    old = dst[part]
                    dst[part] = max(old, qty)
                    warnings.append(
                        f'중복 이미지 충돌 {spec}/{part}: {old} vs {qty} -> {dst[part]} 사용'
                    )

    return merged, warnings


def load_spec_images(image_paths, known_part_numbers=None):
    """이미지 경로 여러 개 -> specs dict.

    spec_filter.load_spec()에서 호출하는 주 진입점.
    known_part_numbers: IGES 추출 실제 품번 집합. 주면 OCR 품번 보정에 쓴다.
    """
    paths = [os.path.abspath(p) for p in image_paths if p]
    if not paths:
        return {}

    results = [
        read_spec_image(p, known_part_numbers=known_part_numbers)
        for p in paths
    ]
    specs, warnings = merge_spec_results(results)

    # 호출부가 원하는 경우 진단 로그를 가져갈 수 있도록 속성 형태 대신
    # module 전역 마지막 결과를 둔다. specs 반환 형식은 기존 Excel과 동일 유지.
    global LAST_OCR_RESULTS, LAST_OCR_WARNINGS
    LAST_OCR_RESULTS = results
    LAST_OCR_WARNINGS = warnings

    return specs


LAST_OCR_RESULTS: List[OCRImageResult] = []
LAST_OCR_WARNINGS: List[str] = []


def write_last_ocr_spec_xlsx(path):
    """직전 OCR 결과를 기존 사양표 xlsx와 같은 형식으로 저장한다.

    왜 필요한가: OCR 결과는 지금까지 용접조건표 생성에만 쓰이고 사라져서,
    잘못 읽었는지 눈으로 대조할 방법이 없었다. 원본 사양표와 같은 배치로
    떨어뜨려 두면 (1) 원본 이미지와 바로 비교할 수 있고, (2) 틀린 칸만
    고쳐서 그 파일을 그대로 다음 실행의 사양표 입력으로 쓸 수 있다.

    배치는 docs의 기존 사양표 xlsx를 그대로 따른다:
        2행 C열부터  사양(ASSY) 품번
        3행 B열부터  부품 품번
        교차 칸      수량
    이 배치는 spec_filter.load_spec()이 그대로 다시 읽을 수 있다.

    순서는 이름순이 아니라 도면에 나온 순서를 유지한다(사양은 연결선
    순서, 품번은 위->아래) - 이름순으로 재정렬하면 원본과 나란히 놓고
    비교하기가 어려워진다.

    OCR 경고가 있으면 'OCR 경고' 시트에 같이 남긴다. 수량을 끝내 확정하지
    못한 칸은 표에서는 빈칸(=0)과 구분되지 않으므로, 어디가 불확실했는지는
    이 시트로만 알 수 있다.

    반환: 저장한 경로. 저장할 결과가 없으면 None.
    """
    if not LAST_OCR_RESULTS:
        return None

    import openpyxl

    # 여러 장을 읽었으면 먼저 나온 순서를 유지하며 이어 붙인다.
    spec_names = []
    part_numbers = []
    for result in LAST_OCR_RESULTS:
        for name in result.spec_names:
            if name not in spec_names:
                spec_names.append(name)
        for part in result.part_numbers:
            if part not in part_numbers:
                part_numbers.append(part)

    merged, _warnings = merge_spec_results(LAST_OCR_RESULTS)

    if not spec_names or not part_numbers:
        return None

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Sheet1'

    for col, spec in enumerate(spec_names, start=3):
        sheet.cell(row=2, column=col, value=spec)

    for row, part in enumerate(part_numbers, start=3):
        sheet.cell(row=row, column=2, value=part)
        for col, spec in enumerate(spec_names, start=3):
            sheet.cell(
                row=row,
                column=col,
                value=int(merged.get(spec, {}).get(part, 0) or 0),
            )

    if LAST_OCR_WARNINGS:
        warn_sheet = workbook.create_sheet('OCR 경고')
        warn_sheet.cell(row=1, column=1, value='OCR 경고')
        for row, warning in enumerate(LAST_OCR_WARNINGS, start=2):
            warn_sheet.cell(row=row, column=1, value=str(warning))

    workbook.save(path)
    return path


def last_ocr_summary():
    """GUI 로그용 간단 요약."""
    spec_count = len({
        s for r in LAST_OCR_RESULTS for s in r.specs
    })
    part_count = len({
        p for r in LAST_OCR_RESULTS for p in r.part_numbers
    })
    return {
        'images': len(LAST_OCR_RESULTS),
        'specs': spec_count,
        'parts': part_count,
        'warnings': list(LAST_OCR_WARNINGS),
    }
