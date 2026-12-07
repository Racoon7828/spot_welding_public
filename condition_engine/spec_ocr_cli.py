# -*- coding: utf-8 -*-
"""사양표 캡처 이미지 -> 사양표 xlsx (GUI 없이 CLI로).

GUI를 띄우지 않고 사양표 이미지만 OCR해서 결과를 엑셀로 뽑는다.
OCR이 제대로 읽었는지 원본 이미지와 대조하거나, 틀린 칸만 고쳐서 그
파일을 다음 실행의 사양표 입력으로 재사용할 때 쓴다.

    # 이미지 한 장
    python condition_engine/spec_ocr_cli.py "docs/.../71610XB0000 사양표.png"

    # 여러 장을 한 표로 병합
    python condition_engine/spec_ocr_cli.py 1.png 2.png -o 사양표.xlsx

    # IGES 추출 CSV를 같이 주면 품번을 실제 품번 후보군에 맞춰 보정한다
    python condition_engine/spec_ocr_cli.py 사양표.png --points weld_panel_result.csv

    # 화면으로만 확인(파일 저장 안 함)
    python condition_engine/spec_ocr_cli.py 사양표.png --dry-run

출력 배치는 기존 사양표 xlsx와 같다(2행 C열부터 사양코드, 3행 B열부터
품번). 그대로 spec_filter.load_spec()이 다시 읽을 수 있다.
"""
from __future__ import annotations

import argparse
import os
import sys
import warnings

# PaddleOCR/paddlepaddle이 import될 때 찍는 안내 문구(ccache 없음, 모델 캐시
# 사용 중 등)가 실제 결과보다 훨씬 길어서 화면이 지저분해진다. 오류는 그대로
# 보이게 두고 안내성 경고만 줄인다.
warnings.filterwarnings('ignore', category=UserWarning, module='paddle')
os.environ.setdefault('GLOG_minloglevel', '2')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import spec_image_reader                                   # noqa: E402
from spec_image_reader import SpecImageReadError           # noqa: E402


def _load_known_part_numbers(points_csv):
    """IGES 추출 CSV에서 실제 판넬 품번 집합을 읽는다. 실패하면 None.

    이걸 주면 OCR 품번을 이 후보군에 맞춰 보정한다 - 도면에는 있는데
    글자가 헷갈리는 경우(0/O, 1/I 등)를 확실할 때만 되돌린다.
    """
    if not points_csv:
        return None

    if not os.path.isfile(points_csv):
        print(f'[경고] 용접점 CSV를 찾을 수 없습니다(품번 보정 없이 진행): {points_csv}',
              file=sys.stderr)
        return None

    try:
        from weld_point_db import read_weld_points
        points = read_weld_points(points_csv)
    except Exception as e:                      # noqa: BLE001
        print(f'[경고] 용접점 CSV를 읽지 못했습니다(품번 보정 없이 진행): {e}',
              file=sys.stderr)
        return None

    known = {
        panel.part_number
        for point in points
        for panel in point.panels
        if panel.part_number
    }

    if not known:
        print('[경고] 용접점 CSV에 품번이 없습니다(품번 보정 없이 진행).',
              file=sys.stderr)
        return None

    return known


def main(argv=None):
    parser = argparse.ArgumentParser(
        description='사양표 캡처 이미지를 OCR해서 사양표 xlsx로 저장한다.',
    )
    parser.add_argument('images', nargs='+',
                        help='사양표 캡처 이미지(PNG/JPG 등). 여러 장이면 한 표로 병합한다.')
    parser.add_argument('-o', '--output',
                        help='저장할 xlsx 경로. 기본: 첫 이미지 옆에 <이미지이름>_사양표_OCR.xlsx')
    parser.add_argument('--points',
                        help='IGES 추출 용접점 CSV. 주면 OCR 품번을 실제 품번 후보군에 맞춰 보정한다.')
    parser.add_argument('--dry-run', action='store_true',
                        help='파일로 저장하지 않고 화면에만 결과를 보여준다.')
    args = parser.parse_args(argv)

    missing = [p for p in args.images if not os.path.isfile(p)]
    if missing:
        print('이미지를 찾을 수 없습니다:', file=sys.stderr)
        for path in missing:
            print(f'  {path}', file=sys.stderr)
        return 2

    # paddlex는 자체 로거로 "Creating model / Model files already exist..."를
    # 직접 찍는다. warnings 필터로는 안 막히고, 실제 결과보다 길어서 화면이
    # 지저분해진다. 오류(ERROR)는 그대로 보이게 두고 안내 문구만 줄인다.
    import logging
    for name in ('paddlex', 'paddle', 'ppocr'):
        logging.getLogger(name).setLevel(logging.ERROR)

    ok, desc = spec_image_reader.check_tesseract()
    if not ok:
        print('Tesseract OCR을 실행할 수 없습니다.', file=sys.stderr)
        print(desc, file=sys.stderr)
        return 3

    backend = spec_image_reader.get_ocr_backend_status()
    print(f'OCR 엔진 : {spec_image_reader.OCR_ENGINE_VERSION}')
    print(f'  Tesseract: {"사용" if backend.get("tesseract_available") else "없음"}')
    if backend.get('paddle_available'):
        print('  PaddleOCR: 사용')
    elif backend.get('paddle_imported'):
        print('  PaddleOCR: 설치됐으나 실행 불가 - 정확도가 떨어집니다')
    else:
        print('  PaddleOCR: 미설치 - 정확도가 떨어집니다 (requirements.txt 설치 순서 참고)')

    known = _load_known_part_numbers(args.points)
    if known:
        print(f'  품번 보정: IGES 품번 {len(known)}개 기준')
    else:
        print('  품번 보정: 없음 (--points 로 IGES 추출 CSV를 주면 켜진다)')
    print()

    # OCR은 이미지 한 장에 수십 초 걸린다(PaddleOCR을 쓰면 더 걸린다).
    # 그동안 아무것도 안 찍히면 멈춘 것처럼 보이므로 미리 알려준다.
    # flush=True: 파이프로 넘길 때 버퍼에 갇혀 안 보이는 걸 막는다.
    print(f'이미지 {len(args.images)}장 OCR 중... '
          f'(장당 수십 초 걸릴 수 있습니다)', flush=True)

    try:
        specs = spec_image_reader.load_spec_images(
            args.images,
            known_part_numbers=known,
        )
    except SpecImageReadError as e:
        print(f'사양표를 읽지 못했습니다: {e}', file=sys.stderr)
        return 1

    if not specs:
        print('사양표에서 읽어낸 내용이 없습니다.', file=sys.stderr)
        return 1

    summary = spec_image_reader.last_ocr_summary()
    print(f'이미지 {summary["images"]}장 / 사양 {summary["specs"]}개 / '
          f'PART NO {summary["parts"]}개')

    warnings = summary.get('warnings') or []
    if warnings:
        print()
        print(f'경고 {len(warnings)}건:')
        for warning in warnings[:20]:
            print(f'  - {warning}')
        if len(warnings) > 20:
            print(f'  ... 외 {len(warnings) - 20}건 (xlsx의 "OCR 경고" 시트에 전부 있음)')

    # 읽은 표를 그대로 화면에 보여준다 - 원본 이미지와 바로 대조하라고.
    spec_names = list(specs)
    parts = []
    for table in specs.values():
        for part in table:
            if part not in parts:
                parts.append(part)

    print()
    print('PART NO'.ljust(16) + ''.join(s.ljust(15) for s in spec_names))
    for part in parts:
        row = ''.join(
            str(specs.get(s, {}).get(part, 0)).ljust(15)
            for s in spec_names
        )
        print(part.ljust(16) + row)

    if args.dry_run:
        print()
        print('(--dry-run 이므로 저장하지 않았습니다)')
        return 0

    output = args.output
    if not output:
        base = os.path.splitext(os.path.basename(args.images[0]))[0]
        output = os.path.join(
            os.path.dirname(os.path.abspath(args.images[0])),
            base + '_사양표_OCR.xlsx',
        )

    saved = spec_image_reader.write_last_ocr_spec_xlsx(output)
    if not saved:
        print('저장할 결과가 없습니다.', file=sys.stderr)
        return 1

    print()
    print(f'저장: {saved}')
    print('틀린 칸을 고친 뒤 이 파일을 그대로 사양표 입력으로 쓸 수 있습니다.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
