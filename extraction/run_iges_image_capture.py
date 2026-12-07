# -*- coding: utf-8 -*-
"""
IGES 단품 이미지 캡처 전용 단독 실행 스크립트
(용접점 거리 계산/정보 추출 없이, IGS 파일 내의 단품 판넬들만 3D 오프스크린 캡처)

사용법:
  python extraction/run_iges_image_capture.py "C:\\path\\to\\model.IGS"
"""

import os
import sys
import time

# iges_parser.py/offscreen_render.py가 이제 이 스크립트와 같은 extraction/
# 폴더에 있다(예전엔 저장소 루트에 있어서 extraction.xxx로 패키지 임포트를
# 했다) - 스크립트 자기 폴더를 sys.path에 넣고 그냥 모듈명으로 바로 불러온다.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from iges_parser import IgesParser
from offscreen_render import OffscreenRenderer


def capture_iges_images(iges_path, out_dir=None):
    if not os.path.exists(iges_path):
        print(f"[오류] IGES 파일을 찾을 수 없습니다: {iges_path}")
        return

    if out_dir is None:
        out_dir = os.path.join(os.path.dirname(os.path.abspath(iges_path)), 'images')

    os.makedirs(out_dir, exist_ok=True)
    t0 = time.perf_counter()
    print(f"\n=== IGES 단품 이미지 캡처 시작: {os.path.basename(iges_path)} ===")
    print(f"저장 대상 폴더: {out_dir}")

    # 1. IGS 파서 초기화 및 판넬 엔티티 로드
    parser = IgesParser(iges_path)
    parser.scan_entities()
    parser.load_model()

    panels_data = parser.panels_data
    if not panels_data:
        print("[경고] 캡처할 유효한 단품 판넬 형상을 찾지 못했습니다.")
        return

    # 2. 품번별로 가장 작은 단품 형상만 1개씩 선별 (상위 어셈블리/중복 제외)
    target_panels = {}
    for p in panels_data:
        part_no = p['info']['part_no']
        if part_no not in target_panels or p['bbox_volume'] < target_panels[part_no]['bbox_volume']:
            target_panels[part_no] = p

    total = len(target_panels)
    print(f"캡처 대상 단품 수: {total}개")

    # 3. 3D 오프스크린 렌더링 실행
    renderer = OffscreenRenderer()
    saved_count = 0

    for idx, (part_no, p_data) in enumerate(target_panels.items(), 1):
        img_path = os.path.join(out_dir, f"{part_no}.png")
        try:
            renderer.render_panel(
                p_data['shape'],
                img_path,
                color=p_data.get('color', (0.5, 0.5, 0.5))
            )
            saved_count += 1
            if idx % 5 == 0 or idx == total:
                print(f"[{idx}/{total}] 캡처 완료 -> {part_no}.png")
        except Exception as e:
            print(f"[{idx}/{total}] 캡처 실패 ({part_no}): {e}")

    elapsed = time.perf_counter() - t0
    print(f"\n=== 캡처 완료 ({elapsed:.1f}초) ===")
    print(f"성공: {saved_count}/{total}개 이미지 저장 완료.")
    print(f"저장 위치: {out_dir}\n")


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("사용법: python extraction/run_iges_image_capture.py <IGES_FILE_PATH> [OUTPUT_DIR]")
        sys.exit(1)

    target_iges = sys.argv[1]
    target_out = sys.argv[2] if len(sys.argv) > 2 else None
    capture_iges_images(target_iges, target_out)
