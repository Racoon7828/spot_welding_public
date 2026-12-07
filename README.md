# spot_welding

3D CAD 중립 포맷(`IGES`) 형상 파싱과 도메인 조건 매칭·예측 엔진을 결합하여, 상용 CAD 실행 없이 용접조건표(Excel)를 자동 생성하는 데스크톱 자동화 솔루션입니다.

---

## 1. 프로젝트 배경 및 아키텍처 개선

* **기존 한계:** 고가의 상용 CAD(CATIA) 라이선스와 프로그램 실행에 의존하는 COM 제어 방식은 처리 속도가 느리고, 용접점 이동·분배 시마다 수작업으로 조건을 재확인해야 하는 병목이 존재했습니다.
* **해결 방안:** `CATIA COM` → `STEP` → **`IGES(.igs/.iges)` 독립 파이프라인**으로 아키텍처를 전면 재설계했습니다. OpenCascade(OCC)로 3D 지오메트리와 색상 메타데이터를 직접 파싱하고, 실측 최단거리 기반 매칭 및 3D 미리보기, 자동 리포트 생성까지 원클릭으로 처리합니다.

---

## 2. 전체 파이프라인 흐름도

```mermaid
flowchart LR
    D1["3D 도면 (.igs/.iges)<br/>지오메트리·색상 로드"] --> GUI["데스크톱 GUI (pywebview)<br/>스팟 용접 조건 자동 조회"]
    D2["과거 승인 조건표 (.xlsx)<br/>구버전/신버전 자동 파싱"] --> GUI
    D3["사양표 (.xlsx)<br/>차종·트림별 판넬 구성"] --> GUI

    GUI --> EX["extraction (OCC)<br/>최단거리 기반 용접점-판넬 매칭<br/>& 오프스크린 이미지 캡처"]
    EX --> CE["condition_engine<br/>규칙 기반 DB 매칭 & ML 조건 예측<br/>(Human-in-the-loop 검증)"]
    CE --> R["최종 산출물<br/>용접조건표(.xlsx) · 판넬 이미지 · 3D STL"]
```

---

## 3. 핵심 기술 및 구현 특징

* **3D 형상 파싱 및 오프스크린 렌더링 (`extraction/`):** OpenCascade(OCC)를 활용해 IGES 파일에서 판넬·용접점 좌표 및 IGES 314 색상 정보를 추출하고, 실측 최단거리 알고리즘으로 판넬 조합을 매칭합니다. 동시에 판넬별 단품 이미지를 오프스크린으로 자동 캡처합니다.
* **다중 포맷 파싱 및 조건 매칭·예측 (`condition_engine/`):**
  * **이종 양식 자동 통합:** 서로 다른 구조의 구버전·신버전 과거 조건표 원본을 별도 변환 없이 메모리상에서 직접 파싱해 조건 DB로 통합합니다.
  * **데이터 무결성 보장 (Human-in-the-loop):** 표기 흔들림과 대체재(ALT)를 정규화해 매칭하며, 불확실하거나 미등록된 조합은 임의로 생성하지 않고 별도 `'검토 필요'` 및 `'매칭 안됨'` 시트로 자동 분리합니다.
* **데스크톱 GUI 및 3D 뷰어 최적화 (`gui/`):** `pywebview` 기반 UI에 `Three.js`와 전용 Web Worker(`stl_worker.js`)를 적용해 대용량 3D STL 미리보기 로딩 병목을 해소했습니다.
* **독립 실행 배포 (`PyInstaller`):** 현장 담당자가 Python이나 CAD 환경 설정 없이 즉시 사용할 수 있도록 `onedir` 방식의 단일 실행 패키지(`.exe`)로 빌드합니다.

---

## 4. 폴더 구조

```text
spot_welding/
├── gui/                  # pywebview 데스크톱 GUI, 백그라운드 워커, Three.js 3D 뷰어
├── extraction/           # OCC 기반 IGES 3D 형상 파싱, 최단거리 매칭, 오프스크린 이미지 캡처
├── condition_engine/     # 이종 조건표 파서(legacy_converter), 조건 매칭 및 Excel 리포트 생성
├── data/
│   ├── mock/             # 단위 테스트 및 검증용 가상 픽스처 생성 스크립트
│   └── raw/              # 출력용 기본 Excel 템플릿 (실데이터는 로컬 환경에서 주입)
├── spot_welding.spec     # PyInstaller 빌드 설정 파일
└── README.md
```

---

## 5. 실행 및 테스트

### GUI 실행
```bash
pip install -r requirements.txt
python gui/app.py
```

### 단위 테스트 (조건 매칭 무결성 검증)
```bash
python -m unittest condition_engine.tests.test_matcher -v
```

### 배포용 실행 파일(.exe) 빌드
```bash
pip install -r requirements-dev.txt
pyinstaller spot_welding.spec
```
