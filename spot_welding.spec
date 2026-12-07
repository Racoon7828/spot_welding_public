# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 빌드 스펙 - 담당자 PC에 배포할 exe(폴더 형태, onedir)를 만든다.

빌드:
    pyinstaller spot_welding.spec

산출물: dist/스팟용접조건자동조회/스팟용접조건자동조회.exe
(그 옆의 data/, gui/web/ 폴더도 실행에 필요하니 exe만 따로 빼서
옮기면 안 되고, dist/스팟용접조건자동조회/ 폴더 전체를 그대로 배포한다)

onedir(폴더)로 만든 이유: onefile은 실행할 때마다 임시 폴더에 압축을
풀어야 해서(pywin32 COM 초기화까지 겹치면) 시작이 눈에 띄게 느리고,
pywin32 DLL 로딩이 onefile 압축 해제 방식과 꼬이는 사례가 알려져 있다 -
onedir이 더 안전하고 재실행도 빠르다.
"""
import glob
import os
import sys

_ROOT = os.path.abspath(SPECPATH)   # 이 스펙 파일이 있는 폴더 = 저장소 최상위
APP_NAME = '스팟용접조건자동조회'

block_cipher = None

# pythonocc-core(OCC)가 쓰는 conda 라이브러리 DLL - Analysis()의 자동 바이너리
# 탐지가 이걸 다 못 잡는다(binaries에 명시해야만 실제로 실행됐던 exe가
# 나왔다 - 안 넣으면 빌드는 되는데 실행이 깨진다). sys.prefix는 지금
# 활성화된 conda 환경 루트라 사람마다 다른 경로가 자동으로 잡힌다.
_conda_bin_dlls = [
    (dll, '.') for dll in glob.glob(os.path.join(sys.prefix, 'Library', 'bin', '*.dll'))
]

# 번들 Tesseract OCR (vendor/tesseract-ocr/, git엔 안 올라감 - .gitignore).
# 로컬 Tesseract-OCR 설치본에서 tesseract.exe/DLL/eng.traineddata만 추려서
# 미리 채워둬야 한다 - 있으면 exe 안에 같이 담겨서 사용자가 따로 설치할
# 필요가 없다(spec_image_reader.py의 _configure_tesseract()가
# sys._MEIPASS/tesseract-ocr를 먼저 찾는다). 없으면 이 부분만 조용히 빠지고
# 나머지 빌드는 그대로 진행된다 - 그 경우 GUI의 "Tesseract OCR 설치" 버튼으로
# 사용자가 직접 설치해야 한다.
_vendor_tesseract = os.path.join(_ROOT, 'vendor', 'tesseract-ocr')
_tesseract_datas = [(_vendor_tesseract, 'tesseract-ocr')] if os.path.isdir(_vendor_tesseract) else []

# PaddleOCR 모델 파일. paddlex가 처음 실행할 때 인터넷에서 받아 사용자
# 홈(~/.paddlex/official_models)에 캐시하는데, 배포본 사용자는 인터넷이
# 없을 수 있고 있어도 첫 실행이 한참 걸린다. 그래서 빌드하는 PC에 이미
# 받아둔 모델을 같이 담고, 런타임에 PADDLE_PDX_MODEL_SOURCE 대신 홈
# 캐시 경로를 그대로 쓰도록 gui/app.py가 환경변수를 잡아준다.
#
# 없으면 이 부분만 조용히 빠진다 - 그 경우 exe는 Tesseract 단독으로
# 동작한다(정확도는 떨어지지만 돌기는 한다).
_paddle_models = os.path.join(os.path.expanduser('~'), '.paddlex', 'official_models')
_paddle_model_datas = (
    [(_paddle_models, 'paddlex_models')] if os.path.isdir(_paddle_models) else []
)

a = Analysis(
    [os.path.join(_ROOT, 'gui', 'app.py')],
    pathex=[
        # extraction/condition_engine을 gui 코드가 sys.path.insert로 직접
        # 끌어다 쓰는 구조라(패키지 상대 임포트가 아니라 평범한 모듈 이름으로
        # import한다) - 정적 분석기가 그 모듈들을 찾게 여기서도 같이 알려줘야
        # 한다. 하나라도 빠지면 "ModuleNotFoundError: No module named 'catia_com'"
        # 식으로 빌드된 exe에서만 터진다.
        os.path.join(_ROOT, 'gui'),
        os.path.join(_ROOT, 'extraction'),
        os.path.join(_ROOT, 'condition_engine'),
    ],
    binaries=_conda_bin_dlls,
    datas=[
        # HTML/CSS/JS 화면 전체(창/작업표시줄 아이콘 icon.ico도 이 안에
        # 같이 있다) - app.py가 sys._MEIPASS/gui/web 밑에서 index.html을
        # 찾는다(_resources_root() 참고). 옛 PySide6 GUI가 쓰던 QSS/SVG는
        # 이제 안 담는다(그 GUI 자체를 지웠다).
        (os.path.join(_ROOT, 'gui', 'web'), 'gui/web'),
        # 조건 DB/사양표/템플릿 등 실 데이터 전체 - data/raw는 git에 안 올라가
        # 있으므로(.gitignore) 빌드 전에 로컬에 실제 파일들을 그대로 채워둬야
        # 이 줄이 의미가 있다 (조건 DB, 사양표, 용접조건표 템플릿 등).
        (os.path.join(_ROOT, 'data', 'raw'), 'data/raw'),
        *_tesseract_datas,
        *_paddle_model_datas,
    ],
    hiddenimports=[
        # gui/worker.py가 sys.path.insert로 끌어온 뒤 평범한 모듈
        # 이름으로 import하는 IGES/OCC 파이프라인 모듈들 - pathex만으로는
        # 정적 분석이 다 못 따라가서 명시적으로 알려줘야 한다(빠지면 빌드된
        # exe에서만 "ModuleNotFoundError: No module named 'iges_extraction'"
        # 식으로 터진다).
        'iges_extraction',
        'iges_parser',
        'parse_parts',
        'offscreen_render',
        'lookup',
        'generate_report',
        # 사양표 캡처 이미지 OCR(로컬) - condition_engine/spec_filter.py가
        # 이미지 입력일 때만 지연 import하고, gui/app.py는 tesseract_installer를
        # 직접 import한다. 둘 다 정적 분석 사각지대라 명시하지 않으면 빌드된
        # exe에서만 ModuleNotFoundError로 터진다.
        'spec_image_reader',
        'tesseract_installer',
        'cv2',
        'pytesseract',
        # PaddleOCR(하이브리드 OCR의 정확도 담당). spec_image_reader가
        # try/except로 지연 import하므로 명시하지 않으면 정적 분석이 못
        # 잡고, 빌드된 exe에서는 조용히 Tesseract 단독으로 폴백해서
        # 정확도만 떨어진다(오류가 안 나서 알아채기 어렵다).
        # 실측: 사양코드 25/27 -> 27/27, PART NO 76/80 -> 80/80,
        #       QTY 24/33 -> 45/45.
        'paddleocr',
        'paddle',
        'paddlex',
        # pywin32는 CATIA COM을 직접 제어하던 이전 방식(코드 삭제됨)에서만
        # 쓰던 의존성이고 지금 GUI(IGES 파이프라인)는 안 쓴다 - 나중에 그
        # 방식을 다시 쓰게 될 걸 대비해 남겨둔다.
        'win32timezone',
        'win32com',
        'win32com.client',
        'pythoncom',
        'pywintypes',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    cipher=block_cipher,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name=APP_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,   # GUI 앱 - 검은 콘솔창 안 띄운다
    icon=os.path.join(_ROOT, 'gui', 'web', 'icon.ico'),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name=APP_NAME,
)
