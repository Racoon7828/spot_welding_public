"""판넬 이미지 검색/자동 크롭/엑셀 삽입.

용접조건표의 PNL①~④ 칸에 품번 텍스트 대신(또는 없으면 텍스트로 대체)
그 부품 이미지를 넣는다. 이미지가 없으면 조용히 건너뛰고 기존처럼
품번 텍스트만 쓴다 - 이미지 폴더 자체가 선택 사항이다.
"""
import re
from pathlib import Path

import numpy as np
from scipy import ndimage

from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter
from openpyxl.utils.units import pixels_to_EMU

try:
    from PIL import Image, ImageChops
except ImportError:
    Image = None
    ImageChops = None


def _part_key(text: str) -> str:
    return re.sub(r'[^A-Z0-9-]', '', str(text).upper())


BACKGROUND_REFERENCE_STEM = '_background_reference'


def build_image_index(image_dir):
    """이미지 폴더의 파일을 품번 prefix 기준으로 색인. 폴더 없으면 빈 색인."""
    image_dir = Path(image_dir)
    index = {}
    if not image_dir.exists():
        return index
    for p in image_dir.iterdir():
        if not p.is_file() or p.suffix.lower() not in {'.png', '.jpg', '.jpeg', '.webp'}:
            continue
        if p.stem == BACKGROUND_REFERENCE_STEM:
            continue   # 배경 원본 - 품번 이미지가 아니다
        stem = re.sub(r'_cropped$', '', p.stem, flags=re.I)
        # 파일명 첫 토큰이 품번인 경우를 우선. 예: 71554P9000 EXTN-..._cropped.png
        token = stem.split()[0] if stem.split() else stem
        index.setdefault(_part_key(token), p)
    return index


def find_background_reference(image_dir):
    """panel_capture.py가 같이 찍어둔 '빈 화면' 원본을 찾는다. 없으면 None.

    카티아 캡처 세션 하나에서만 유효하다(창 크기가 같아야 픽셀 diff가
    맞는다) - 그래서 caputre_panel_images가 매번 같은 폴더에 새로 찍어둔다.
    """
    image_dir = Path(image_dir)
    if not image_dir.exists():
        return None
    for ext in ('.jpg', '.jpeg', '.png'):
        p = image_dir / f'{BACKGROUND_REFERENCE_STEM}{ext}'
        if p.exists():
            return p
    return None


def _white_regions_to_transparent(arr, white_threshold=248, min_hole_area=32):
    """흰 배경/홀만 투명 마스크로 만든다.

    - 화면 가장자리와 연결된 흰색 영역은 외곽 배경으로 본다.
    - 외곽과 연결되지 않은 흰색 영역도 일정 크기 이상이면 판넬의 Hole로 본다.
    - 아주 작은 내부 흰색 점은 하이라이트/안티앨리어싱일 수 있어 유지한다.

    이렇게 하면 단순히 '흰색 픽셀 전부 삭제'하는 것보다 판넬 테두리와
    밝은 표면 표현을 덜 훼손하면서 내부 구멍은 투명하게 만들 수 있다.
    """
    rgb = arr[:, :, :3]
    is_white = np.all(rgb >= white_threshold, axis=2)
    if not is_white.any():
        return np.zeros(is_white.shape, dtype=bool)

    # 8방향 연결: 대각선으로 이어진 흰 배경도 한 덩어리로 취급한다.
    structure = np.ones((3, 3), dtype=np.uint8)
    labels, num = ndimage.label(is_white, structure=structure)
    if num == 0:
        return np.zeros(is_white.shape, dtype=bool)

    transparent = np.zeros(is_white.shape, dtype=bool)

    # 이미지 테두리에 닿는 흰색 컴포넌트 = 외곽 배경
    border_labels = np.unique(np.concatenate((
        labels[0, :], labels[-1, :], labels[:, 0], labels[:, -1]
    )))
    border_labels = border_labels[border_labels != 0]
    if border_labels.size:
        transparent |= np.isin(labels, border_labels)

    # 외곽과 분리된 큰 흰색 컴포넌트 = 판넬 내부 Hole
    counts = np.bincount(labels.ravel())
    for label_id in range(1, len(counts)):
        if label_id in border_labels:
            continue
        if counts[label_id] >= min_hole_area:
            transparent |= labels == label_id

    return transparent


def crop_transparent_or_white(src, dst, white_threshold=248, pad=4, min_hole_area=32):
    """흰 배경과 판넬 내부 Hole을 투명 처리하고 부품 영역에 맞춰 크롭한다.

    외곽 배경 + 내부의 충분히 큰 흰색 구멍만 Alpha=0으로 만들고,
    판넬 테두리와 작은 밝은 하이라이트는 가능한 한 유지한다.
    """
    src, dst = Path(src), Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(src) as im:
        im = im.convert('RGBA')
        arr = np.array(im)

        transparent = _white_regions_to_transparent(
            arr, white_threshold=white_threshold, min_hole_area=min_hole_area
        )
        arr[transparent, 3] = 0

        im = Image.fromarray(arr, mode='RGBA')
        bbox = im.getchannel('A').getbbox()

        if bbox:
            left, top, right, bottom = bbox
            bbox = (max(0, left - pad), max(0, top - pad),
                    min(im.width, right + pad), min(im.height, bottom + pad))
            im = im.crop(bbox)
        im.save(dst, 'PNG')
    return dst


def _keep_largest_component(mask):
    """전경(255) 덩어리가 서로 안 붙어있는 채로 여러 개면 제일 큰 것만 남긴다.

    MULTI-LINK 참조 폴더처럼 CATIA 쪽에서 안전하게 숨길 방법이 없는(숨기면
    캡처하려던 진짜 판넬까지 같이 사라지는) 형상이 화면에 계속 남아있는
    도면이 실제로 있었다(71610-XB000_HXFT0123) - 배경과의 diff만으로는
    그것도 "배경이 아닌 부분"으로 똑같이 잡히니, 캡처마다 서로 다른 자리에
    떨어져 있는 덩어리로 나눠서(4방향 연결) 제일 큰 것 하나만 남기고
    나머지는 배경 취급한다. 캡처할 때 화면에 실제로 보이는 건 대개 우리가
    토글한 목표 판넬이 제일 크므로(레퍼런스/링크 조각은 상대적으로 작음),
    가장 큰 덩어리 = 진짜 판넬로 본다.

    캡처 해상도가 2000x1500(300만 픽셀)이라 예전처럼 픽셀 단위 순수
    파이썬 BFS로 돌리면 이미지 한 장에 수십 초~몇 분씩 걸렸다(실제로
    겪음 - 리포트 생성이 "멈춘 것처럼" 보였다). scipy.ndimage.label로
    같은 4방향 연결 성분 분석을 C 레벨에서 벡터 연산으로 처리해 초 단위로
    끝낸다.
    """
    arr = np.asarray(mask) == 255
    if not arr.any():
        return mask   # 전경이 아예 없음 - 손댈 필요 없다
    # structure=[[0,1,0],[1,1,1],[0,1,0]]: 원래 코드와 동일한 4방향(상하좌우) 연결
    structure = np.array([[0, 1, 0], [1, 1, 1], [0, 1, 0]])
    labeled, num = ndimage.label(arr, structure=structure)
    if num == 0:
        return mask
    counts = np.bincount(labeled.ravel())
    counts[0] = 0   # 배경(라벨 0) 제외
    largest_label = int(counts.argmax())
    out = np.where(labeled == largest_label, 255, 0).astype(np.uint8)
    return Image.fromarray(out, mode='L')


def remove_background_by_reference(src, background_ref, dst, tolerance=18, pad=4):
    """캡처 세션의 '빈 화면' 원본과 픽셀 차이를 비교해 외곽 배경 및 내부 홀을 투명 처리한다.

    카티아 캡처 배경은 흰색이 아니라 짙은 그라디언트라 crop_transparent_or_white
    (흰 배경 가정)로는 거의 못 잘라낸다. 대신 같은 화면에서 판넬만 없는 상태를
    미리 찍어두고(panel_capture.py), 그것과의 차이가 나는 부분만 부품으로
    본다 - 크로마키와 같은 원리라 rembg 없이도 외곽 배경 및 내부 홀을 정확히 지울 수 있다.
    """
    src, dst = Path(src), Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(src) as im, Image.open(background_ref) as bg:
        im = im.convert('RGB')
        bg = bg.convert('RGB')
        if im.size != bg.size:
            raise ValueError('배경 원본과 캡처 이미지 크기가 다릅니다')
        diff = ImageChops.difference(im, bg).convert('L')
        # 배경과 차이가 tolerance 이하인 영역(외곽 배경 및 내부 홀)은 투명(0), 부품은 불투명(255)
        raw_mask = diff.point(lambda v: 0 if v <= tolerance else 255)
        mask = _keep_largest_component(raw_mask)   # 잔상/컴퍼스 등 다른 잡다한 형상 제거
        bbox = mask.getbbox()
        if not bbox:
            raise ValueError('배경과 구분되는 영역을 찾지 못했습니다')
        left, top, right, bottom = bbox
        bbox = (max(0, left - pad), max(0, top - pad),
                min(im.width, right + pad), min(im.height, bottom + pad))
        rgba = im.convert('RGBA').crop(bbox)
        rgba.putalpha(mask.crop(bbox))
        rgba.save(dst, 'PNG')
    return dst



def prepare_image(part_number, image_index, cache_dir, background_ref=None):
    """품번으로 원본 이미지를 찾아 배경을 지운(또는 크롭한) 캐시 경로를 돌려준다. 없으면 None.

    background_ref가 있으면(카티아 자동 캡처) 그걸로 정확히 배경을 지우고,
    없으면(수동으로 지정한 이미지 폴더) 흰배경 크롭을 쓴다. background_ref로
    시도했는데 실패한 경우엔 흰배경 크롭으로 안 넘어간다 - 이 배경은 흰색이
    아니라서 그 폴백도 어차피 못 자르고 트리까지 그대로 찍힌 원본을 그대로
    내보내게 된다(실제로 겪음) - 차라리 품번 텍스트로 깔끔하게 빠지는 게 낫다.

    같은 품번은 용접점마다 반복해서 나오는데(140개 용접점에 판넬 16종류뿐),
    매번 새로 배경을 지우면(플러드필 포함, 장당 1~2초) 리포트 하나 만드는 데
    몇 분씩 걸린다(실제로 겪음) - 이미 처리된 결과가 cache_dir에 있으면
    그대로 재사용한다. 실패했던 품번도 마커 파일로 기억해뒀다가 다시 시도하지
    않는다(안 될 걸 매번 다시 시도하는 것도 같은 낭비이므로).
    """
    if Image is None:
        return None   # Pillow 미설치 - 이미지 기능은 그냥 건너뛴다
    src = image_index.get(_part_key(part_number))
    if not src:
        return None
    out = Path(cache_dir) / f'{_part_key(part_number)}_cropped.png'
    failed_marker = Path(cache_dir) / f'{_part_key(part_number)}.failed'
    src_mtime = Path(src).stat().st_mtime
    if out.exists() and out.stat().st_mtime >= src_mtime:
        return out
    if failed_marker.exists() and failed_marker.stat().st_mtime >= src_mtime:
        return None
    if background_ref is not None:
        try:
            result = remove_background_by_reference(src, background_ref, out)
            failed_marker.unlink(missing_ok=True)   # 이번엔 성공 - 옛날 실패 흔적 정리
            return result
        except Exception:
            failed_marker.parent.mkdir(parents=True, exist_ok=True)
            failed_marker.touch()
            return None
    try:
        return crop_transparent_or_white(src, out)
    except Exception:
        return src   # 크롭 실패해도 원본은 써본다


def _get_column_width(ws, col_idx):
    """지정된 열(1-based)의 너비(문자 수)를 구한다. openpyxl의 range 정의까지 모두 검색."""
    if hasattr(ws, 'column_dimensions'):
        col_let = get_column_letter(col_idx)
        if col_let in ws.column_dimensions:
            cd = ws.column_dimensions[col_let]
            if cd.width and float(cd.width) > 0:
                return float(cd.width)
        for cd in ws.column_dimensions.values():
            if hasattr(cd, 'min') and hasattr(cd, 'max') and cd.min is not None and cd.max is not None:
                if cd.min <= col_idx <= cd.max and cd.width and float(cd.width) > 0:
                    return float(cd.width)
    if hasattr(ws, 'sheet_format') and getattr(ws.sheet_format, 'defaultColWidth', None):
        return float(ws.sheet_format.defaultColWidth)
    return 8.43


def _col_width_to_pixels(width_chars):
    """Excel 열 너비(문자 수)를 실제 화면 픽셀(96 DPI 기준)로 변환."""
    if width_chars is None or width_chars <= 0:
        return 72
    # 한국어 윈도우 엑셀(맑은 고딕 11pt, 96 DPI): 1문자당 약 8px + 셀 여백 5px
    return int(round(width_chars * 8.0 + 5.0))


def _get_cell_dimensions_px(ws, row_idx, col_idx):
    """지정된 셀(또는 병합 셀)의 가로/세로 크기를 픽셀 단위로 계산한다."""
    # 1. 현재 데이터 셀(row_idx, col_idx)이 직접 병합 범위에 속하는지 확인
    merged_range = None
    if hasattr(ws, 'merged_cells') and ws.merged_cells:
        for r in ws.merged_cells.ranges:
            if r.min_row <= row_idx <= r.max_row and r.min_col <= col_idx <= r.max_col:
                merged_range = r
                break

    if merged_range:
        total_w_px = sum(
            _col_width_to_pixels(_get_column_width(ws, c))
            for c in range(merged_range.min_col, merged_range.max_col + 1)
        )
        total_h_px = 0
        for r_num in range(merged_range.min_row, merged_range.max_row + 1):
            h = ws.row_dimensions[r_num].height if r_num in ws.row_dimensions else None
            rh = max(h, 55.0) if (h is not None and h > 0) else 55.0
            total_h_px += int(rh * (96.0 / 72.0))
        return total_w_px, total_h_px
    else:
        cw = _get_column_width(ws, col_idx)
        w_px = _col_width_to_pixels(cw)

        h = ws.row_dimensions[row_idx].height if row_idx in ws.row_dimensions else None
        rh = max(h, 55.0) if (h is not None and h > 0) else 55.0
        h_px = int(rh * (96.0 / 72.0))
        return w_px, h_px


def insert_panel_image(ws, cell, image_path, max_width_px=92, max_height_px=68):
    """셀(또는 병합 셀)의 중앙에 맞춰 비율 유지한 채 이미지를 삽입. 성공하면 True."""
    if not image_path or not Path(image_path).exists():
        return False
    try:
        img = XLImage(str(image_path))
    except Exception:
        return False
    w, h = float(img.width), float(img.height)
    if w <= 0 or h <= 0:
        return False
    scale = min(max_width_px / w, max_height_px / h, 1.0)   # 확대는 안 함
    img_w = max(1, int(w * scale))
    img_h = max(1, int(h * scale))
    img.width = img_w
    img.height = img_h

    # 셀 좌표 파싱 (문자열 'E5' 또는 Cell 객체 지원)
    if isinstance(cell, str):
        row_1based, col_1based = coordinate_to_tuple(cell.upper())
    elif hasattr(cell, 'row') and hasattr(cell, 'column'):
        row_1based, col_1based = cell.row, cell.column
    else:
        img.anchor = cell
        ws.add_image(img)
        return True

    # 셀(또는 병합 셀)의 픽셀 크기 계산
    cell_w_px, cell_h_px = _get_cell_dimensions_px(ws, row_1based, col_1based)

    # 가로/세로 중앙 정렬 오프셋 (여백의 1/2)
    col_offset_px = max(0, int((cell_w_px - img_w) / 2))
    row_offset_px = max(0, int((cell_h_px - img_h) / 2))

    # 0-indexed 위치 및 EMU 단위 오프셋으로 OneCellAnchor 생성
    col_0based = col_1based - 1
    row_0based = row_1based - 1

    marker = AnchorMarker(
        col=col_0based,
        colOff=int(pixels_to_EMU(col_offset_px)),
        row=row_0based,
        rowOff=int(pixels_to_EMU(row_offset_px))
    )
    size = XDRPositiveSize2D(int(pixels_to_EMU(img_w)), int(pixels_to_EMU(img_h)))
    img.anchor = OneCellAnchor(_from=marker, ext=size)

    ws.add_image(img)
    return True
