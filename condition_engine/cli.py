"""lookup.py / generate_report.py가 같이 쓰는 입력 파일 옵션.

실제 추출 파일은 이름이 `weld_panel_result.csv`처럼 다르고, 차종·ASSY별로
여러 개가 나온다. 파일을 `data/raw/`로 옮겨 이름을 바꾸지 않고도 돌릴 수 있게
경로를 옵션으로 받는다. (data/mock은 테스트 픽스처 전용 - 실 데이터/빌드용
파일은 data/raw에 둔다.)

    --points      ① 용접점 CSV (CATIA 추출 결과)
    --conditions  ③ 조건 DB 엑셀 (기존 승인 용접조건표)
    --master      ② 품번 마스터 CSV
"""
import argparse
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_RAW = os.path.join(_HERE, '..', 'data', 'raw')

DEFAULT_WELD_POINTS = os.path.join(_RAW, 'weld_points.csv')
DEFAULT_PART_MASTER = os.path.join(_RAW, 'part_master.csv')
DEFAULT_CONDITION_DB = os.path.join(_RAW, 'weld_condition_mock.xlsx')


def add_source_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument('--points', default=DEFAULT_WELD_POINTS,
                        help='용접점 CSV (CATIA 추출 결과). 기본: data/raw/weld_points.csv')
    parser.add_argument('--conditions', default=DEFAULT_CONDITION_DB,
                        help='조건 DB 엑셀 (기존 승인 용접조건표). 기본: data/raw/weld_condition_mock.xlsx')
    parser.add_argument('--master', default=DEFAULT_PART_MASTER,
                        help='품번 마스터 CSV. 기본: data/raw/part_master.csv')
    parser.add_argument('--spec', default=None,
                        help='사양(ASSY)별 부품 구성표 엑셀 (선택). 지정하면 조합이 그 사양에서 '
                             '성립하는지 같이 보여준다. 기본은 미지정(사양 검증 안 함).')
    parser.add_argument('--similar', type=float, default=None, metavar='임계값',
                        help='정확일치 실패 시 유사조건을 추천할 신뢰도 임계값(0~1), 예: --similar 0.6. '
                             '기본은 미지정(유사조건 추천 안 함, 정확일치 없으면 그냥 검토 필요).')


def check_inputs(args) -> None:
    """없는 파일을 지정했으면 바로 알려준다.

    지정한 경로가 틀렸는데 기본값으로 조용히 돌아가면 엉뚱한 데이터로 결과가
    나오므로, 파일이 없으면 실행하지 않는다. (마스터는 없어도 동작하므로 경고만)
    """
    missing = []
    if not os.path.exists(args.points):
        missing.append(f'  용접점 CSV : {args.points}')
    if not os.path.exists(args.conditions):
        missing.append(f'  조건 DB    : {args.conditions}')
    if missing:
        print('입력 파일을 찾을 수 없습니다.', file=sys.stderr)
        print('\n'.join(missing), file=sys.stderr)
        sys.exit(1)

    if not os.path.exists(args.master):
        print(f'[알림] 품번 마스터가 없어 건너뜁니다: {args.master}', file=sys.stderr)
