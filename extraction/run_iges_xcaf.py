# -*- coding: utf-8 -*-
"""IGS XCAF 파이프라인 독립 실행 스크립트.

사용법
------
conda activate DL_PY311
python extraction/run_iges_xcaf.py <IGS파일경로> [옵션]

옵션
----
  --bom <xlsx>      BOM 엑셀 파일 경로 (판넬 보강 정보용, 선택)
  --out <csv>       출력 CSV 경로 (기본: <IGS파일명>_weld_panel_result.csv)
  --max-hit <mm>    판넬 매칭 허용 거리(mm) (기본: 0.05)

예시
----
  python run_iges_xcaf.py "C:/KDT_14/comp_pjt/71610-XB000_HXFT0123.igs" \\
      --bom "C:/KDT_14/comp_pjt/71550-P9000_HP9S0181.xlsx" \\
      --out "C:/KDT_14/comp_pjt/71610-XB000_HXFT0123_weld_panel_result.csv"
"""

import argparse
import csv
import os
import sys
import time

# iges_parser.py 등이 이제 이 스크립트와 같은 extraction/ 폴더에 있다
# (예전엔 저장소 루트에 있어서 extraction/을 따로 sys.path에 넣어야
# 했다) - 스크립트 자기 폴더를 넣는다.
_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

# Fix stdout encoding for Windows
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass

from iges_parser import IgesParser


# ─────────────────────────────────────────────────────────────────────────────
# BOM 읽기
# ─────────────────────────────────────────────────────────────────────────────

def load_bom(bom_path: str) -> dict:
    """
    BOM 엑셀을 pandas 로 읽어 {part_no -> {'material', 'thickness'}} 딕셔너리 반환.

    컬럼명 자동 탐지:
      - 품번: '품번', 'Part No', 'part_no', 'PART_NO', 'PartNumber', ...
      - 재질: '재질', 'Material', 'material', 'MATERIAL', ...
      - 두께: '두께', 'Thickness', 'thickness', 'T', ...

    BOM 파일이 없거나 읽기 실패하면 빈 dict 반환 (파이프라인은 IGS만으로 계속).
    """
    if not bom_path or not os.path.isfile(bom_path):
        print(f'[BOM] 파일 없음 또는 경로 오류: {bom_path!r}')
        return {}

    try:
        import pandas as pd
    except ImportError:
        print('[BOM] pandas 가 설치되어 있지 않아 BOM 읽기를 건너뜁니다.')
        return {}

    try:
        # 여러 시트 중 첫 번째 시트 또는 전체를 스캔
        xl = pd.ExcelFile(bom_path, engine='openpyxl')
        bom_df = None
        for sheet in xl.sheet_names:
            df = xl.parse(sheet, header=None)
            # 헤더 행 탐지: '품번' 또는 'part' 가 포함된 행을 찾음
            for row_idx in range(min(10, len(df))):
                row_vals = [str(v).lower() for v in df.iloc[row_idx]]
                if any(k in v for v in row_vals for k in ('품번', 'part', 'partno')):
                    df.columns = df.iloc[row_idx]
                    df = df[row_idx + 1:].reset_index(drop=True)
                    bom_df = df
                    break
            if bom_df is not None:
                break

        if bom_df is None:
            print('[BOM] 헤더 행을 찾지 못했습니다. 첫 행을 헤더로 사용합니다.')
            bom_df = pd.read_excel(bom_path, engine='openpyxl')

        # 컬럼 이름 정규화 (소문자, 공백 제거)
        col_map = {str(c): str(c).lower().replace(' ', '').replace('_', '')
                   for c in bom_df.columns}

        def find_col(keywords):
            for col, norm in col_map.items():
                for kw in keywords:
                    if kw in norm:
                        return col
            return None

        pno_col  = find_col(['품번', 'partno', 'partnumber', 'part'])
        mat_col  = find_col(['재질', 'material', 'mat'])
        thk_col  = find_col(['두께', 'thickness', 'thk', 'thicknes'])

        if pno_col is None:
            print('[BOM] 품번 컬럼을 찾지 못했습니다. BOM 연동 없이 진행합니다.')
            return {}

        bom_dict = {}
        for _, row in bom_df.iterrows():
            pno = str(row.get(pno_col, '')).strip()
            if not pno or pno in ('nan', 'None', ''):
                continue
            entry = {}
            if mat_col:
                entry['material'] = str(row.get(mat_col, '')).strip()
            if thk_col:
                try:
                    entry['thickness'] = float(str(row.get(thk_col, '')).replace('T', '').replace('t', '').strip())
                except (ValueError, TypeError):
                    pass
            bom_dict[pno] = entry

        print(f'[BOM] {len(bom_dict)}개 품번 로드 완료 ({os.path.basename(bom_path)})')
        return bom_dict

    except Exception as e:
        print(f'[BOM] 읽기 오류: {e}. BOM 없이 진행합니다.')
        return {}


# ─────────────────────────────────────────────────────────────────────────────
# BOM 으로 결과 보강
# ─────────────────────────────────────────────────────────────────────────────

def enrich_with_bom(results: list, bom: dict) -> list:
    """
    결과 rows 의 material/thickness 가 비어있을 때 BOM 으로 채움.
    BOM 이 비어있으면 그냥 반환.
    """
    if not bom:
        return results
    for row in results:
        pno = row.get('part_number', '')
        if pno in bom:
            entry = bom[pno]
            if not row.get('material') and 'material' in entry:
                row['material'] = entry['material']
            if not row.get('thickness') and 'thickness' in entry:
                row['thickness'] = entry['thickness']
    return results


# ─────────────────────────────────────────────────────────────────────────────
# CSV 저장
# ─────────────────────────────────────────────────────────────────────────────

CSV_FIELDS = [
    'weld_no', 'weld_name', 'panel_no',
    'part_number', 'material', 'thickness',
    'distance', 'overlap_expected', 'weld_point_no',
]


def save_csv(results: list, out_path: str) -> str:
    """결과를 CSV 로 저장. 파일이 잠겨있으면 _2, _3 ... 접미사 시도."""
    root, ext = os.path.splitext(out_path)
    for i in range(1, 21):
        candidate = out_path if i == 1 else f'{root}_{i}{ext}'
        try:
            with open(candidate, 'w', encoding='utf-8-sig', newline='') as f:
                writer = csv.DictWriter(f, fieldnames=CSV_FIELDS,
                                        extrasaction='ignore')
                writer.writeheader()
                writer.writerows(results)
            return candidate
        except PermissionError:
            continue
    raise SystemExit(f'CSV 저장 실패: {out_path}')


# ─────────────────────────────────────────────────────────────────────────────
# 메인 파이프라인
# ─────────────────────────────────────────────────────────────────────────────

def run_pipeline(igs_path: str, bom_path: str | None = None,
                 out_csv: str | None = None,
                 max_hit_mm: float = 5.0) -> str:
    """
    전체 파이프라인 실행.

    Returns
    -------
    str
        저장된 CSV 파일 경로
    """
    t0 = time.perf_counter()

    # ── 1. BOM 로드 ──────────────────────────────────────────────────────────
    bom = load_bom(bom_path) if bom_path else {}

    # ── 2. IGS 엔티티 및 지오메트리 파싱 + 매칭 ──────────────────────────────
    parser = IgesParser(igs_path, max_hit_mm=max_hit_mm)
    results = parser.run()

    # ── 3. BOM 으로 재질/두께 보강 ────────────────────────────────────────────
    results = enrich_with_bom(results, bom)

    # ── 4. CSV 저장 ───────────────────────────────────────────────────────────
    if out_csv is None:
        base = os.path.splitext(igs_path)[0]
        out_csv = base + '_weld_panel_result.csv'

    saved = save_csv(results, out_csv)

    t1 = time.perf_counter()
    print(f'\n=== 완료 ({t1 - t0:.1f}초) ===')
    print(f'결과 행 수  : {len(results)}')
    print(f'판넬 수     : {len(parser.panels_data)}')
    print(f'용접점 수   : {len(parser.weld_entities)}')
    print(f'저장 파일   : {saved}')
    return saved


# ─────────────────────────────────────────────────────────────────────────────
# CLI 진입점
# ─────────────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(
        description='IGES XCAF 트리 기반 용접점-판넬 매칭 파이프라인'
    )
    ap.add_argument('igs', help='처리할 IGS 파일 경로')
    ap.add_argument('--bom',     default=None,
                    help='BOM 엑셀 파일 경로 (선택)')
    ap.add_argument('--out',     default=None,
                    help='출력 CSV 경로 (기본: <IGS>_weld_panel_result.csv)')
    ap.add_argument('--max-hit', type=float, default=5.0,
                    help='판넬 매칭 허용 거리(mm) (기본: 5.0)')
    args = ap.parse_args()

    if not os.path.isfile(args.igs):
        sys.exit(f'오류: IGS 파일을 찾을 수 없습니다: {args.igs!r}')

    run_pipeline(
        igs_path    = args.igs,
        bom_path    = args.bom,
        out_csv     = args.out,
        max_hit_mm  = args.max_hit,
    )


if __name__ == '__main__':
    main()
