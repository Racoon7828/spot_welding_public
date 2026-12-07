"""사양(ASSY)별 부품 구성 필터.

specification.xlsx 구조:
    1행 = 사양(ASSY) 품번들
    1열 = 부품(파트) 품번들
    값  = 그 사양에 해당 부품이 몇 개 들어가는지 (0=없음, 1개, 2개...)

용도:
    거리/좌표 등으로 추출된 판넬 조합이 그 사양에서 실제로 성립하는지 검증한다.

핵심 원칙:
    - 사양표에 명시적으로 0이면 제외
    - qty > 0이면 허용
    - 구조상 판정 불가(None)는 성급하게 버리지 않음
    - IGES Type402 ASSY -> 단품 관계 활용
    - 단품 품번 suffix와 현재 사양 suffix를 직접 동일시하지 않음
    - 동일 physical slot의 variant는 최대 1개만 최종 조합에 포함
"""

import os
import re
from collections import Counter
from itertools import combinations

import openpyxl

import structural_context


# ---------------------------------------------------------------------------
# 기본 사양표 로딩
# ---------------------------------------------------------------------------

_PART_NO_RE = re.compile(
    r"^[0-9A-Z][0-9A-Z\-/]{4,}$",
    re.IGNORECASE,
)


def _looks_like_part_no(value):
    if value is None:
        return False

    text = str(value).strip()
    return bool(text) and bool(_PART_NO_RE.match(text))


# ── 사양표 판별 가드 (2026-09-02) ────────────────────────────────────
# load_spec()이 아무 xlsx나 받아 '뭔가'를 돌려주던 게 문제였다. 결과로 나온
# 용접조건표를 넣어보니 'SPFC590'(재질), '0.7'(두께), '일치'(용접조건 칸),
# 'REL SURFACE'를 사양 품번으로 읽어서 사양 24개짜리 표를 만들어냈다
# (전 파일 전수 스캔 중 발견 - 결과_사양필터_검증 폴더의 산출물 6개 전부).
# 그게 DB에 올라가면 spec_entries가 오염되고, check_combo()가 엉뚱한
# 판넬을 '사양 미포함'으로 떨어뜨린다. 조용히 틀리는 쪽이 제일 위험하다.
#
# 사양표의 정의(아진 표 기준)를 그대로 검사한다:
#   열 이름 = 사양 ASSY 품번   -> 품번 모양이어야 한다
#   행 이름 = 부품 품번        -> 품번 모양이어야 한다
#   값      = 그 사양에 몇 개  -> 0 이상 MAX_QTY 이하의 정수
# 0.7(두께)도 220(가압력)도 수량이 될 수 없으므로 여기서 걸린다.
#
# strict=False 로 예전 동작(무조건 읽기)으로 돌아갈 수 있게 남겨둔다 -
# 형식이 다른 사양표가 나중에 들어왔을 때 진단용으로 쓰기 위함이다.
MAX_QTY = 9

# 용접조건표에만 나오는 머리글. 상단에 이게 보이면 사양표가 아니다.
_COND_MARKERS = ('전류', '통전', '가압', '용접점', '스퀴즈', '권수비',
                 '유지시간', '판넬 조합', '판넬조합', '용접 조건', '겹수')


def _note(rejects, msg):
    if rejects is not None:
        rejects.append(msg)


def _qty_or_none(v):
    """셀 값을 '수량'으로 해석한다. 수량이 될 수 없으면 None을 돌려준다.
    빈칸은 0(그 사양에 안 들어감)으로 본다 - 원래 동작과 같다."""
    if v is None:
        return 0
    if isinstance(v, str):
        t = v.strip()
        if not t:
            return 0
        v = t
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None                     # 재질명 등 문자열
    if f != int(f) or f < 0 or f > MAX_QTY:
        return None                     # 0.7, 9.3, 220, -1
    return int(f)


def _looks_like_condition_sheet(ws, scan=25):
    """시트 상단에 용접조건표 머리글이 있는지 본다."""
    lim_r = min(scan, ws.max_row or 0)
    lim_c = min(scan, ws.max_column or 0)
    for r in range(1, lim_r + 1):
        for c in range(1, lim_c + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and any(m in v for m in _COND_MARKERS):
                return True
    return False


def _find_table_origins(ws, scan=15):
    """사양표 좌상단 후보를 찾는다.

    한 시트에 여러 표 블록이 나란히 있는 경우도 지원한다.
    """

    lim_r = min(scan, ws.max_row)
    lim_c = min(scan, ws.max_column)

    found = []
    used_cols = set()

    for r in range(1, lim_r + 1):
        for c in range(1, lim_c + 1):
            if c in used_cols:
                continue

            names = [
                cc
                for cc in range(c + 1, ws.max_column + 1)
                if _looks_like_part_no(ws.cell(r, cc).value)
            ]

            if (
                len(names) >= 2
                and r + 1 <= ws.max_row
                and _looks_like_part_no(ws.cell(r + 1, c).value)
            ):
                found.append((r, c))
                used_cols.add(c)

    if found:
        return sorted(found, key=lambda rc: rc[1])

    # 사양 열이 한 개뿐인 표
    for r in range(1, lim_r + 1):
        for c in range(1, lim_c + 1):
            if (
                c + 1 <= ws.max_column
                and r + 1 <= ws.max_row
                and _looks_like_part_no(ws.cell(r, c + 1).value)
                and _looks_like_part_no(ws.cell(r + 1, c).value)
            ):
                return [(r, c)]

    return [(1, 1)]


def _load_spec_sheet(ws, specs, strict=True, rejects=None):
    """시트 한 장을 읽어 specs 에 합친다. 같은 사양이 여러 시트/블록에
    나뉘어 있으면 부품 목록을 이어 붙인다(먼저 읽은 값을 유지).

    strict=True(기본)이면 위 '사양표 판별 가드' 기준을 통과한 열만 받는다.
    예전엔 블록을 읽으면서 곧바로 specs에 넣어서, 나중에 '이 열은 사양이
    아니었다'는 걸 알아도 되돌릴 수가 없었다. 그래서 블록을 통째로 읽어
    두고(block) 열 단위로 검증한 다음에 합친다.
    """
    if strict and _looks_like_condition_sheet(ws):
        _note(rejects, f"[{ws.title}] 용접조건표 머리글이 보여 건너뜀")
        return specs

    origins = _find_table_origins(ws)

    for i, (head_row, key_col) in enumerate(origins):

        if i + 1 < len(origins):
            col_end = origins[i + 1][1] - 1
        else:
            col_end = ws.max_column

        cols = {}

        for c in range(key_col + 1, col_end + 1):
            v = ws.cell(head_row, c).value
            if v is None or not str(v).strip():
                continue
            name = str(v).strip()
            if strict and not _looks_like_part_no(name):
                _note(rejects, f"[{ws.title}] 열 '{name[:30]}': 사양 품번 모양이 아님")
                continue
            cols[c] = name
        if not cols:
            continue

        block = {name: {} for name in cols.values()}
        bad = {}
        for r in range(head_row + 1, ws.max_row + 1):
            part = ws.cell(r, key_col).value
            if part is None or not str(part).strip():
                continue

            part = str(part).strip()
            if strict and not _looks_like_part_no(part):
                continue                  # 부품 품번이 아닌 행(설명·합계 등)
            for c, spec in cols.items():
                if part in block[spec]:
                    continue
                raw = ws.cell(r, c).value
                qty = _qty_or_none(raw)
                if qty is None:
                    bad.setdefault(spec, str(raw)[:20])
                    qty = 0
                block[spec][part] = qty

        for spec, table in block.items():
            if strict:
                if spec in bad:
                    _note(rejects, f"[{ws.title}] 열 '{spec}': 수량이 아닌 값 '{bad[spec]}'")
                    continue
                if len(table) < 2:
                    _note(rejects, f"[{ws.title}] 열 '{spec}': 부품 행이 {len(table)}개뿐")
                    continue
                if not any(table.values()):
                    _note(rejects, f"[{ws.title}] 열 '{spec}': 전부 0(포함 부품 없음)")
                    continue
            dest = specs.setdefault(spec, {})
            for part_no, qty in table.items():
                dest.setdefault(part_no, qty)   # 먼저 읽은 블록/시트 값 유지
    return specs


def load_spec(source, known_part_numbers=None, strict=True, rejects=None):
    """사양표 입력 -> {사양품번: {부품품번: 수량}}.

    지원 입력:
      - .xlsx 경로 1개: 기존 Excel 방식(시트가 여러 장이면 전부 읽어 합친다 -
        예전엔 첫 시트만 읽어서, 사양을 시트별로 나눠 놓은 표는 나머지가
        통째로 무시됐다(요구사항으로 지적됨))
      - .xlsx 경로 list/tuple: 엑셀 여러 개를 합친다(실제로 요청받음 - 사양이
        파일별로 나뉘어 있는 경우가 있어서, 프론트가 이미지/엑셀을 안 섞이게
        관리하는 전제로 여러 개를 받아 병합한다). 같은 사양이름에 같은
        품번이 여러 파일에 걸쳐 있으면 나중 파일 값이 앞을 덮어쓴다.
      - 이미지 경로 1개: OpenCV + Tesseract 로컬 OCR
      - 이미지 경로 list/tuple: 여러 캡처를 OCR 후 병합

    known_part_numbers: IGES 추출로 이미 알고 있는 실제 판넬 품번 집합.
    이미지 입력일 때만 쓰인다 - OCR 품번을 이 후보군에 맞춰 보정한다
    (spec_image_reader._correct_part_number). xlsx 입력은 사람이 직접
    적은 값이라 보정 대상이 아니다.

    strict: True(기본)면 '사양표처럼 생긴 표'만 받는다. 결과 용접조건표를
        잘못 넣었을 때 조용히 엉뚱한 사양표를 만들어내지 않기 위함이다
        (위 '사양표 판별 가드' 주석 참고). 하나도 못 읽으면 이유를 찍고
        빈 dict를 돌려준다 - 예외를 던지면 GUI 실행이 통째로 멈춘다.
    rejects: list를 넘기면 제외 사유가 여기 쌓인다(업로드 화면 진단용).

    외부 API는 사용하지 않는다.
    """

    if not source:
        return {}

    if isinstance(source, (list, tuple)):
        if not source:
            return {}
        first_ext = os.path.splitext(str(source[0]))[1].lower()
        if first_ext == '.xlsx':
            merged = {}
            for one_path in source:
                one = load_spec(one_path, known_part_numbers=known_part_numbers)
                for name, table in one.items():
                    merged.setdefault(name, {}).update(table)
            return merged

        from spec_image_reader import load_spec_images

        return load_spec_images(
            source,
            known_part_numbers=known_part_numbers,
        )

    path = str(source)
    ext = os.path.splitext(path)[1].lower()

    if ext in (
        ".png",
        ".jpg",
        ".jpeg",
        ".bmp",
        ".tif",
        ".tiff",
    ):
        from spec_image_reader import load_spec_images

        return load_spec_images(
            [path],
            known_part_numbers=known_part_numbers,
        )

    if ext != ".xlsx":
        raise ValueError(
            f"지원하지 않는 사양표 형식입니다: {path}\n"
            "지원: .xlsx 또는 PNG/JPG/BMP/TIF 이미지"
        )

    wb = openpyxl.load_workbook(
        path,
        data_only=True,
    )

    specs = {}
    local = [] if rejects is None else rejects
    for ws in wb.worksheets:
        _load_spec_sheet(ws, specs, strict=strict, rejects=local)
    specs = {name: table for name, table in specs.items() if table}
    if not specs and local:
        print(f"[사양표] {os.path.basename(path)}: 사양표로 읽을 표가 없습니다.")
        for line in local[:8]:
            print(f"         - {line}")
        if len(local) > 8:
            print(f"         ... 외 {len(local) - 8}건")
    return specs


def diagnose_spec(source):
    """(specs, 제외사유 목록)을 돌려준다. 업로드 화면에서 '왜 안 읽혔는지'를
    보여주기 위한 것 - load_spec()은 이유를 콘솔에만 찍는다."""
    reasons = []
    specs = load_spec(source, strict=True, rejects=reasons)
    return specs, reasons


def spec_list(specs):
    return list(specs.keys())


# ---------------------------------------------------------------------------
# 품번 / 사양 token
# ---------------------------------------------------------------------------

def normalize_part_no(part_no):
    """하이픈/공백/언더스코어 제거 후 대문자화."""

    if not part_no:
        return ""

    return re.sub(
        r"[\s\-_]+",
        "",
        str(part_no),
    ).upper()


def _is_direct_subpart_digit(k_norm, p_norm):
    if len(k_norm) < 5 or len(p_norm) < 5:
        return False

    k5 = k_norm[4]
    p5 = p_norm[4]

    if not (
        k5.isdigit()
        and p5.isdigit()
    ):
        return False

    return int(p5) == int(k5) + 1


def _observed_spec_tokens(specs):
    """사양표 이름에서 실제 사용 중인 사양 token을 추출한다."""

    tokens = set()

    for raw in specs or {}:
        text = str(raw or "").strip()

        if not text:
            continue

        parts = [
            normalize_part_no(x)
            for x in re.split(
                r"[\s\-_/\\]+",
                text,
            )
            if str(x).strip()
        ]

        if len(parts) >= 2:
            if len(parts[-1]) >= 2:
                tokens.add(parts[-1])

    return tokens


def _requested_spec_token(spec_name, specs):
    """현재 요청 사양의 token 반환."""

    tokens = _observed_spec_tokens(specs)

    text = str(spec_name or "").strip()

    parts = [
        normalize_part_no(x)
        for x in re.split(
            r"[\s\-_/\\]+",
            text,
        )
        if str(x).strip()
    ]

    if (
        len(parts) >= 2
        and parts[-1] in tokens
    ):
        return parts[-1], tokens

    norm = normalize_part_no(spec_name)

    for tok in sorted(
        tokens,
        key=len,
        reverse=True,
    ):
        if (
            norm.endswith(tok)
            and len(norm) > len(tok)
        ):
            return tok, tokens

    return None, tokens


# ---------------------------------------------------------------------------
# Type402 ASSY 구조
# ---------------------------------------------------------------------------

def _variant_member_sets(
    assy_key,
    assy_to_parts=None,
    assy_variants=None,
):
    """ASSY 하나의 Type402 하위 단품 집합."""

    key = normalize_part_no(assy_key)

    out = []

    if assy_variants:
        for rec in (
            assy_variants.get(key, ()) or ()
        ):

            if isinstance(rec, dict):
                vals = rec.get("parts", ())
            else:
                vals = rec

            members = {
                normalize_part_no(x)
                for x in (vals or ())
                if normalize_part_no(x)
            }

            if (
                members
                and members not in out
            ):
                out.append(members)

    if (
        not out
        and assy_to_parts
    ):
        members = {
            normalize_part_no(x)
            for x in (
                assy_to_parts.get(key, ())
                or ()
            )
            if normalize_part_no(x)
        }

        if members:
            out.append(members)

    return out


def _variant_path_tokens(
    rec,
    observed_tokens,
):
    """branch 이름/ancestor에 포함된 사양 token."""

    if not isinstance(rec, dict):
        return set()

    texts = [
        rec.get("name", "")
    ] + list(
        rec.get("ancestors", ())
        or ()
    )

    haystack = " ".join(
        normalize_part_no(x)
        for x in texts
        if x
    )

    return {
        tok
        for tok in observed_tokens
        if tok and tok in haystack
    }


def _family_variant_records(
    assy_key,
    spec_name,
    specs,
    assy_variants,
):
    """같은 ASSY family의 Type402 branch를 모은다."""

    if not assy_variants:
        return []

    key = normalize_part_no(assy_key)

    req_token, observed_tokens = (
        _requested_spec_token(
            spec_name,
            specs,
        )
    )

    keys = [key]

    assy_token = None

    for tok in sorted(
        observed_tokens,
        key=len,
        reverse=True,
    ):
        if (
            key.endswith(tok)
            and len(key) > len(tok)
        ):
            assy_token = tok
            break

    if assy_token:

        stem = key[:-len(assy_token)]

        for other in assy_variants:

            nk = normalize_part_no(other)

            if nk == key:
                continue

            if not nk.startswith(stem):
                continue

            tail = nk[len(stem):]

            if tail in observed_tokens:
                keys.append(nk)

    out = []
    seen = set()

    for k in keys:

        for rec in (
            assy_variants.get(k, ())
            or ()
        ):

            if isinstance(rec, dict):

                members = frozenset(
                    normalize_part_no(x)
                    for x in (
                        rec.get("parts")
                        or ()
                    )
                    if normalize_part_no(x)
                )

                path_tokens = frozenset(
                    _variant_path_tokens(
                        rec,
                        observed_tokens,
                    )
                )

                # branch 자체가 특정 사양만 명시하면
                # 요청 사양과 맞지 않는 branch는 제외.
                if (
                    req_token
                    and path_tokens
                    and req_token not in path_tokens
                ):
                    continue

                sig = (
                    members,
                    path_tokens,
                )

                if (
                    members
                    and sig not in seen
                ):
                    seen.add(sig)

                    out.append(
                        (
                            set(members),
                            set(path_tokens),
                            rec,
                        )
                    )

            else:

                members = frozenset(
                    normalize_part_no(x)
                    for x in (rec or ())
                    if normalize_part_no(x)
                )

                if members:
                    sig = (
                        members,
                        frozenset(),
                    )

                    if sig not in seen:
                        seen.add(sig)

                        out.append(
                            (
                                set(members),
                                set(),
                                {
                                    "parts":
                                        list(members)
                                },
                            )
                        )

    # -------------------------------------------------------------------
    # 구조 메타데이터에 요청 variant가 직접 없을 때의 보수적 family fallback
    #
    # 예:
    #   사양표에는 AAAAA-EK030 이 활성인데
    #   IGES Type402에는 같은 family의 AAAAA-EK000만 실제 branch로 존재하고,
    #   실제 하위 physical part를 그 branch가 재사용하는 경우가 있다.
    #
    # 요청 token과 "선두 문자 family"가 같은 구조 variant가 정확히 1개일 때만
    # 그 branch를 재사용한다. 후보가 2개 이상이면 추정하지 않고 빈 결과 유지.
    # 특정 차종/사양/품번 문자열은 사용하지 않는다.
    # -------------------------------------------------------------------
    if (
        not out
        and assy_token
        and req_token
        and 'stem' in locals()
    ):
        def _variant_alpha_prefix(token):
            m = re.match(
                r"^[A-Z]+",
                normalize_part_no(token),
            )
            return m.group(0) if m else ""

        req_prefix = _variant_alpha_prefix(req_token)

        if req_prefix:
            compatible = []

            for other in assy_variants:
                nk = normalize_part_no(other)

                if not nk.startswith(stem):
                    continue

                tail = nk[len(stem):]

                if tail not in observed_tokens:
                    continue

                if _variant_alpha_prefix(tail) != req_prefix:
                    continue

                compatible.append((tail, nk))

            compatible_tokens = {
                tail for tail, _nk in compatible
            }

            # 같은 문자 family의 구조 variant가 하나뿐일 때만 안전하게 재사용
            if len(compatible_tokens) == 1:
                fallback_token = next(iter(compatible_tokens))

                for tail, nk in compatible:
                    if tail != fallback_token:
                        continue

                    for rec in (
                        assy_variants.get(nk, ())
                        or ()
                    ):
                        if isinstance(rec, dict):
                            members = frozenset(
                                normalize_part_no(x)
                                for x in (
                                    rec.get("parts")
                                    or ()
                                )
                                if normalize_part_no(x)
                            )

                            if not members:
                                continue

                            path_tokens = frozenset(
                                _variant_path_tokens(
                                    rec,
                                    observed_tokens,
                                )
                            )

                            sig = (
                                members,
                                path_tokens,
                            )

                            if sig not in seen:
                                seen.add(sig)
                                out.append(
                                    (
                                        set(members),
                                        set(path_tokens),
                                        rec,
                                    )
                                )
                        else:
                            members = frozenset(
                                normalize_part_no(x)
                                for x in (rec or ())
                                if normalize_part_no(x)
                            )

                            if members:
                                sig = (
                                    members,
                                    frozenset(),
                                )

                                if sig not in seen:
                                    seen.add(sig)
                                    out.append(
                                        (
                                            set(members),
                                            set(),
                                            {
                                                "parts":
                                                    list(members)
                                            },
                                        )
                                    )

    return out


def _collect_assy_members(
    assy_key,
    spec_name=None,
    specs=None,
    assy_to_parts=None,
    assy_variants=None,
):
    """활성 ASSY가 현재 사양에서 허용하는 단품 union."""

    key = normalize_part_no(assy_key)

    exact_variants = _variant_member_sets(
        key,
        assy_to_parts=None,
        assy_variants=assy_variants,
    )

    # 실제 physical leaf가 자기 자신을 member로 가지는 경우
    if (
        exact_variants
        and any(
            key in members
            for members in exact_variants
        )
    ):
        return {key}

    records = _family_variant_records(
        key,
        spec_name,
        specs,
        assy_variants,
    )

    if records:
        merged = set()

        for members, _tokens, _rec in records:
            merged.update(members)

        return merged

    variants = _variant_member_sets(
        key,
        assy_to_parts=assy_to_parts,
        assy_variants=None,
    )

    merged = set()

    for members in variants:
        merged.update(members)

    return merged


def _collect_exact_assy_members(
    assy_key,
    assy_to_parts=None,
    assy_variants=None,
):
    """exact ASSY key의 하위 단품만 반환."""

    key = normalize_part_no(assy_key)

    variants = _variant_member_sets(
        key,
        assy_to_parts=assy_to_parts,
        assy_variants=assy_variants,
    )

    merged = set()

    for members in variants:
        merged.update(members)

    return merged


def _active_assy_members(
    spec_map,
    spec_name=None,
    specs=None,
    assy_to_parts=None,
    assy_variants=None,
):
    """현재 사양에서 활성 ASSY가 허용하는 단품 map."""

    allowed = {}

    for assy_key, raw_qty in (
        spec_map or {}
    ).items():

        try:
            qty = int(raw_qty or 0)
        except (TypeError, ValueError):
            qty = 0

        if qty <= 0:
            continue

        members = _collect_assy_members(
            assy_key,
            spec_name=spec_name,
            specs=specs,
            assy_to_parts=assy_to_parts,
            assy_variants=assy_variants,
        )

        for member in members:
            allowed[member] = max(
                allowed.get(member, 0),
                qty,
            )

    return allowed


def get_spec_part_qty(
    spec_map,
    part_number,
    assy_to_parts=None,
    assy_variants=None,
    candidate_parts=None,
    spec_name=None,
    specs=None,
):
    """현재 사양에서 part가 몇 개 허용되는지 반환.

    반환:
        >0   사용 가능
        0    명시적 제외
        None 구조상 미확정
    """

    if not spec_map or not part_number:
        return None

    # exact
    if part_number in spec_map:
        return int(
            spec_map[part_number]
            or 0
        )

    p_norm = normalize_part_no(
        part_number
    )

    if not p_norm:
        return None

    for key, value in spec_map.items():
        if normalize_part_no(key) == p_norm:
            return int(value or 0)

    if assy_to_parts or assy_variants:

        active_members = (
            _active_assy_members(
                spec_map,
                spec_name=spec_name,
                specs=specs,
                assy_to_parts=assy_to_parts,
                assy_variants=assy_variants,
            )
        )

        if p_norm in active_members:
            return active_members[p_norm]

        # 명시적 qty=0 ASSY의 exact branch
        for key, value in spec_map.items():

            try:
                qty = int(value or 0)
            except (TypeError, ValueError):
                qty = 0

            if qty > 0:
                continue

            members = (
                _collect_exact_assy_members(
                    key,
                    assy_to_parts=
                        assy_to_parts,
                    assy_variants=
                        assy_variants,
                )
            )

            if p_norm in members:
                return 0

        return None

    # 구조정보가 없는 구 버전 fallback
    if len(p_norm) >= 9:

        prefix4 = p_norm[:4]
        suffix5 = p_norm[-5:]

        for key, value in spec_map.items():

            k_norm = normalize_part_no(
                key
            )

            if (
                len(k_norm) >= 9
                and k_norm[:4] == prefix4
                and k_norm[-5:] == suffix5
                and _is_direct_subpart_digit(
                    k_norm,
                    p_norm,
                )
            ):
                return int(value or 0)

        for key, value in spec_map.items():

            k_norm = normalize_part_no(
                key
            )

            if (
                len(k_norm) >= 9
                and k_norm[:4] == prefix4
                and _is_direct_subpart_digit(
                    k_norm,
                    p_norm,
                )
            ):
                qty = int(value or 0)

                if qty > 0:
                    return qty

    return None


# ---------------------------------------------------------------------------
# 기본 조합 검증
# ---------------------------------------------------------------------------

def check_combo(
    part_numbers,
    spec_name,
    specs,
    assy_to_parts=None,
    assy_variants=None,
):
    """조합이 해당 사양에서 성립하는지 확인."""

    table = specs.get(spec_name)

    if table is None:
        return True, ""

    need = Counter(
        pn
        for pn in part_numbers
        if pn
    )

    missing = []
    short = []

    for pn, count in need.items():

        have = get_spec_part_qty(
            table,
            pn,
            assy_to_parts=assy_to_parts,
            assy_variants=assy_variants,
            candidate_parts=part_numbers,
            spec_name=spec_name,
            specs=specs,
        )

        if have is None:
            continue

        if have == 0:
            missing.append(pn)

        elif have < count:
            short.append(
                f"{pn}"
                f"({count}개 필요/"
                f"{have}개 보유)"
            )

    if missing:
        return (
            False,
            "사양 미포함: "
            + ", ".join(missing),
        )

    if short:
        return (
            False,
            "수량 부족: "
            + ", ".join(short),
        )

    return True, ""


def find_specs_for_combo(
    part_numbers,
    specs,
    assy_to_parts=None,
    assy_variants=None,
):
    return [
        spec_name
        for spec_name in specs
        if check_combo(
            part_numbers,
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
        )[0]
    ]


# ---------------------------------------------------------------------------
# structure_combo
# ---------------------------------------------------------------------------

def _parse_structure_combos(
    panels,
    expected_count=None,
):
    """CSV structure_combo 문자열을 품번 조합으로 변환."""

    texts = []

    for panel in panels or ():

        text = (
            getattr(
                panel,
                "structure_combo",
                "",
            )
            or ""
        ).strip()

        if (
            text
            and text not in texts
        ):
            texts.append(text)

    combos = []
    seen = set()

    for text in texts:

        for raw_combo in text.split("|"):

            parts = [
                x.strip()
                for x in raw_combo.split("+")
                if x.strip()
            ]

            if not parts:
                continue

            if (
                expected_count is not None
                and len(parts) > expected_count
            ):
                continue

            norm = tuple(
                normalize_part_no(x)
                for x in parts
                if normalize_part_no(x)
            )

            if not norm:
                continue

            if norm in seen:
                continue

            seen.add(norm)
            combos.append(parts)

    return combos


def _panels_for_combo(
    panels,
    combo,
):
    by_part = {}

    for panel in panels or ():

        key = normalize_part_no(
            getattr(
                panel,
                "part_number",
                "",
            )
        )

        if key:
            by_part.setdefault(
                key,
                [],
            ).append(panel)

    used = Counter()
    selected = []

    for part in combo:

        key = normalize_part_no(part)

        choices = by_part.get(
            key,
            (),
        )

        index = used[key]

        if index >= len(choices):
            return []

        selected.append(
            choices[index]
        )

        used[key] += 1

    return selected


# ---------------------------------------------------------------------------
# Physical-slot variant collision
# ---------------------------------------------------------------------------

_VARIANT_SLOT_DISTANCE_TOL = 1.0e-3
_VARIANT_SLOT_VECTOR_TOL = 1.0e-3


def _panel_variant_base(
    part_number,
):
    """physical panel family prefix."""

    norm = normalize_part_no(
        part_number
    )

    if not norm:
        return ""

    match = re.match(
        r"^([0-9A-Z]{5})",
        norm,
    )

    return (
        match.group(1)
        if match
        else norm
    )


def _panel_stack_vector(panel):
    """stack vector normalized."""

    try:
        vals = (
            getattr(
                panel,
                "stack_dx",
                None,
            ),
            getattr(
                panel,
                "stack_dy",
                None,
            ),
            getattr(
                panel,
                "stack_dz",
                None,
            ),
        )

        if any(
            value in (None, "")
            for value in vals
        ):
            return None

        x, y, z = (
            float(value)
            for value in vals
        )

        norm = (
            x * x
            + y * y
            + z * z
        ) ** 0.5

        if norm <= 1.0e-12:
            return None

        return (
            x / norm,
            y / norm,
            z / norm,
        )

    except (TypeError, ValueError):
        return None


def _panel_distance(panel):
    value = getattr(
        panel,
        "distance",
        None,
    )

    try:
        if value is None:
            return 999999.0

        return float(value)

    except (TypeError, ValueError):
        return 999999.0


def _same_physical_variant_slot(
    a,
    b,
    distance_tol=
        _VARIANT_SLOT_DISTANCE_TOL,
    vector_tol=
        _VARIANT_SLOT_VECTOR_TOL,
):
    """두 candidate가 같은 physical slot의 대체 variant인지."""

    base_a = _panel_variant_base(
        getattr(
            a,
            "part_number",
            "",
        )
    )

    base_b = _panel_variant_base(
        getattr(
            b,
            "part_number",
            "",
        )
    )

    if (
        not base_a
        or base_a != base_b
    ):
        return False

    distance_a = _panel_distance(a)
    distance_b = _panel_distance(b)

    if (
        abs(
            distance_a
            - distance_b
        )
        > distance_tol
    ):
        return False

    vector_a = _panel_stack_vector(a)
    vector_b = _panel_stack_vector(b)

    # legacy CSV
    if (
        vector_a is None
        or vector_b is None
    ):
        return True

    # signed vector 비교.
    # 반대 방향은 별도 적층면이므로 collision 아님.
    return all(
        abs(x - y) <= vector_tol
        for x, y in zip(
            vector_a,
            vector_b,
        )
    )


def _combo_has_variant_collision(
    combo_panels,
):
    """한 조합 안에 같은 physical slot variant가 2개 이상인지."""

    panels = list(
        combo_panels or ()
    )

    for i in range(len(panels)):
        for j in range(
            i + 1,
            len(panels),
        ):
            if _same_physical_variant_slot(
                panels[i],
                panels[j],
            ):
                return True

    return False


# ---------------------------------------------------------------------------
# v8.5 핵심: Type402 구조 기반 same-slot variant 선택
# ---------------------------------------------------------------------------

def _requested_branch_specificity(
    part_number,
    spec_name,
    specs,
    assy_variants,
):
    """현재 사양 token으로 끝나는 Type402 key 중
    해당 physical part를 포함하는 가장 작은 branch 크기.

    작은 branch일수록 구조상 더 구체적인 근거로 본다.

    매우 중요:
        physical part 품번 자체의 suffix가 요청 사양 suffix와
        동일해야 한다고 가정하지 않는다.
    """

    if not assy_variants:
        return None

    part = normalize_part_no(
        part_number
    )

    req_token, _ = (
        _requested_spec_token(
            spec_name,
            specs,
        )
    )

    if (
        not part
        or not req_token
    ):
        return None

    best = None

    for raw_key, records in (
        assy_variants or {}
    ).items():

        key = normalize_part_no(
            raw_key
        )

        if not key:
            continue

        # 여기서는 leaf part suffix가 아니라
        # STRUCTURE KEY의 사양 token을 본다.
        if not key.endswith(
            req_token
        ):
            continue

        if len(key) <= len(req_token):
            continue

        for rec in records or ():

            if isinstance(rec, dict):
                vals = (
                    rec.get(
                        "parts",
                        (),
                    )
                    or ()
                )
            else:
                vals = rec or ()

            members = {
                normalize_part_no(x)
                for x in vals
                if normalize_part_no(x)
            }

            if part not in members:
                continue

            size = len(members)

            if size <= 0:
                continue

            if (
                best is None
                or size < best
            ):
                best = size

    return best


def _immediate_branch_token_match(
    part_number,
    spec_name,
    specs,
    assy_variants,
):
    """physical part의 가장 가까운 parent branch와 요청 사양 비교.

    2 = immediate parent에 요청 token 존재
    1 = immediate parent에 사양 token 없음(shared)
    0 = immediate parent에 다른 사양 token만 있음
    """

    if not assy_variants:
        return 1

    part = normalize_part_no(
        part_number
    )

    req_token, observed_tokens = (
        _requested_spec_token(
            spec_name,
            specs,
        )
    )

    if (
        not part
        or not req_token
        or not observed_tokens
    ):
        return 1

    records = (
        assy_variants.get(
            part,
            (),
        )
        or ()
    )

    saw_variant_parent = False

    for rec in records:

        if not isinstance(rec, dict):
            continue

        ancestors = list(
            rec.get(
                "ancestors",
                (),
            )
            or ()
        )

        if not ancestors:
            continue

        # 가장 가까운 부모만 본다.
        immediate = normalize_part_no(
            ancestors[0]
        )

        tokens = {
            tok
            for tok in observed_tokens
            if (
                tok
                and tok in immediate
            )
        }

        if not tokens:
            continue

        saw_variant_parent = True

        if req_token in tokens:
            return 2

    if saw_variant_parent:
        return 0

    return 1


def _explicit_branch_tokens_for_record(
    rec,
    observed_tokens,
):
    """Type402 record의 *명시적* 사양 branch token만 추출한다.

    여기서는 ``[EN000]`` 같은 대괄호 branch label만 근거로 쓴다.
    일반 품번/ASSY 이름 안에 우연히 들어 있는 suffix는 절대 branch 근거로
    사용하지 않는다. 예를 들어 physical leaf가 ``...EK000``이어도 그것만으로
    EK000 사양 전용이라고 판단하지 않는다.

    반환값은 이 record에서 확인된 사양 token 집합이다. ``[COMMON]``처럼
    사양 token이 없는 label은 빈 집합으로 남는다.
    """

    if not isinstance(rec, dict):
        return set()

    tokens = set()

    texts = [
        rec.get("name", ""),
    ] + list(
        rec.get("ancestors", ())
        or ()
    )

    for raw_text in texts:
        if not raw_text:
            continue

        # 명시적인 Type402 branch label만 본다.
        # part/ASSY 품번 suffix와 사양 suffix를 직접 비교하지 않기 위함이다.
        for label in re.findall(
            r"\[([^\]]+)\]",
            str(raw_text),
        ):
            label_norm = normalize_part_no(
                label
            )

            for token in observed_tokens:
                if (
                    token
                    and token in label_norm
                ):
                    tokens.add(token)

    return tokens


def _panel_explicit_branch_compatibility(
    part_number,
    spec_name,
    specs,
    assy_variants,
):
    """physical panel이 명시적 Type402 branch와 호환되는지 판정한다.

    반환:
        True  : 요청 사양 token이 명시된 branch가 존재
        False : 모든 명시적 사양 branch가 다른 사양이고 요청 branch는 없음
        None  : 명시적 사양 근거가 없거나 COMMON/shared 구조라 판단 불가

    중요한 원칙:
        - physical leaf 품번 suffix는 비교하지 않는다.
        - ``[SPEC]`` 형태의 구조 branch label만 강한 제외 근거로 사용한다.
        - 같은 physical part가 요청 branch와 다른 branch 양쪽에서 재사용되면
          True가 되어 양쪽 사양에서 모두 사용할 수 있다.
        - ``[COMMON]``처럼 사양 token이 없는 record가 하나라도 있으면
          shared 가능성이 있으므로 보수적으로 None을 반환한다.
    """

    if not assy_variants:
        return None

    part = normalize_part_no(
        part_number
    )

    req_token, observed_tokens = (
        _requested_spec_token(
            spec_name,
            specs,
        )
    )

    if (
        not part
        or not req_token
        or not observed_tokens
    ):
        return None

    records = (
        assy_variants.get(
            part,
            (),
        )
        or ()
    )

    if not records:
        return None

    saw_other_specific = False
    saw_neutral_or_shared = False

    for rec in records:
        if not isinstance(rec, dict):
            saw_neutral_or_shared = True
            continue

        rec_tokens = (
            _explicit_branch_tokens_for_record(
                rec,
                observed_tokens,
            )
        )

        if req_token in rec_tokens:
            return True

        if rec_tokens:
            saw_other_specific = True
        else:
            # [COMMON] / branch marker 없음 / 구버전 구조 등은
            # 강제로 제외하지 않는다.
            saw_neutral_or_shared = True

    if (
        saw_other_specific
        and not saw_neutral_or_shared
    ):
        return False

    return None


def _filter_explicit_branch_incompatible_panels(
    panels,
    spec_name,
    specs,
    assy_variants=None,
):
    """현재 사양과 명백히 반대인 Type402 branch panel을 먼저 제거한다.

    기존 same-slot variant 선택은 후보가 2개 이상 같이 잡힐 때는 잘
    동작했지만, 반대 사양 전용 panel이 혼자 후보로 들어온 경우에는 그대로
    통과할 수 있었다. 이 함수는 *후보 개수와 무관하게* 명시적 branch
    evidence를 먼저 검사한다.

    특정 차종/사양/품번을 하드코딩하지 않으며, 구조 JSON의 ``[SPEC]``
    label과 사양표에서 관찰된 token만 사용한다.

    반환:
        (filtered_panels, removed_count)
    """

    panels = list(
        panels or ()
    )

    if (
        not panels
        or not assy_variants
    ):
        return panels, 0

    table = (
        specs.get(
            spec_name,
            {},
        )
        if specs
        else {}
    )

    kept = []
    removed = 0

    for panel in panels:
        pn = getattr(
            panel,
            "part_number",
            "",
        )

        direct = _direct_spec_qty(
            table,
            pn,
        )

        # 사양표에 physical part 자체가 직접 +수량으로 명시돼 있으면
        # 그것을 구조 label보다 강한 근거로 본다.
        if (
            direct is not None
            and direct > 0
        ):
            kept.append(panel)
            continue

        # 직접 0이면 기존 규칙대로 명확한 제외.
        if (
            direct is not None
            and direct <= 0
        ):
            removed += 1
            continue

        compatibility = (
            _panel_explicit_branch_compatibility(
                pn,
                spec_name,
                specs,
                assy_variants,
            )
        )

        if compatibility is False:
            removed += 1
            continue

        kept.append(panel)

    return kept, removed



# ---------------------------------------------------------------------------
# v8.8 - 용접점 자체 option branch 판정
# ---------------------------------------------------------------------------

_OPTION_MARKER_SPEC_CACHE = {}


def _explicit_bracket_labels_from_record(rec):
    """Type402 record의 대괄호 branch label을 정규화해서 반환한다.

    예를 들어 ``[ABC](2)``는 ``ABC``가 된다. 괄호 밖의 OCC/CATIA
    인스턴스 번호는 애초에 정규식 캡처에 들어오지 않는다.

    중요한 점은 label의 *문자열 의미*를 여기서 해석하지 않는다는 것이다.
    어떤 옵션명이 어떤 사양인지는 현재 도면의 ``assy_variants``에서
    자동으로 학습한다.
    """

    if not isinstance(rec, dict):
        return set()

    values = [rec.get("name", "")]
    values.extend(rec.get("ancestors", ()) or ())
    values.extend(rec.get("branch_group_names", ()) or ())

    labels = set()

    for raw_text in values:
        if not raw_text:
            continue

        for label in re.findall(
            r"\[([^\]]+)\]",
            str(raw_text),
        ):
            norm = normalize_part_no(label)
            if norm:
                labels.add(norm)

    return labels


def _option_marker_spec_token_map(
    specs,
    assy_variants,
):
    """도면의 option marker -> 사양 token 관계를 자동 학습한다.

    예를 들어 한 Type402 leaf가 동시에 ``[SPEC_A]``와 ``[OPTION_X]`` 아래에
    있고, 다른 leaf가 ``[SPEC_B]``와 ``[OPTION_Y]`` 아래에 있다면 현재
    도면에서 OPTION_X -> SPEC_A, OPTION_Y -> SPEC_B 관계를 추론할 수 있다.

    특정 차종/사양/품번/옵션 문자열은 전혀 하드코딩하지 않는다.

    안전 규칙:
      - 사양표에서 실제 관찰된 token만 사용한다.
      - 한 record가 정확히 하나의 사양 token을 명시할 때만 학습 근거로 쓴다.
      - marker가 여러 사양 token과 함께 관찰되면 모호하므로 버린다.
      - 사양 token 자체가 들어 있는 label은 marker로 사용하지 않는다.

    결과는 같은 ``assy_variants`` 객체에 대해 캐시한다. GUI 실행 중 구조
    메타데이터는 불변으로 취급되므로 매 용접점마다 전체 구조를 다시 훑지 않는다.
    """

    if not specs or not assy_variants:
        return {}

    _requested, observed_tokens = _requested_spec_token(
        next(iter(specs), ""),
        specs,
    )

    observed_tokens = {
        normalize_part_no(token)
        for token in (observed_tokens or ())
        if normalize_part_no(token)
    }

    if not observed_tokens:
        return {}

    cache_key = (
        id(assy_variants),
        len(assy_variants),
        tuple(sorted(observed_tokens)),
    )

    cached = _OPTION_MARKER_SPEC_CACHE.get(cache_key)
    if cached is not None:
        return cached

    marker_tokens = {}

    for records in (assy_variants or {}).values():
        for rec in records or ():
            if not isinstance(rec, dict):
                continue

            rec_tokens = {
                normalize_part_no(token)
                for token in _explicit_branch_tokens_for_record(
                    rec,
                    observed_tokens,
                )
                if normalize_part_no(token)
            }

            # 한 record가 여러 사양을 동시에 명시하면 shared/ambiguous로 본다.
            if len(rec_tokens) != 1:
                continue

            token = next(iter(rec_tokens))

            for label in _explicit_bracket_labels_from_record(rec):
                # [EN000] 같은 사양 label 자체는 alias 학습 대상이 아니다.
                if any(
                    observed
                    and observed in label
                    for observed in observed_tokens
                ):
                    continue

                marker_tokens.setdefault(
                    label,
                    set(),
                ).add(token)

    # 한 marker가 정확히 하나의 사양에서만 관찰될 때만 강한 근거로 사용.
    learned = {
        marker: next(iter(tokens))
        for marker, tokens in marker_tokens.items()
        if len(tokens) == 1
    }

    _OPTION_MARKER_SPEC_CACHE[cache_key] = learned
    return learned


def _weld_option_marker_compatibility(
    weld_name,
    spec_name,
    specs,
    weld_context,
    assy_variants,
):
    """weld 자체의 option branch가 현재 사양과 호환되는지 판정한다.

    기존 ``structural_context.weld_applicable_to_spec``은 weld ancestor 안에
    ``[EN000]``처럼 사양 token이 직접 적힌 경우를 잘 처리한다. 그러나 실제
    도면에는 weld 쪽에는 ``[OPTION_X]``만 있고 panel/ASSY 쪽 Type402에는
    ``[SPEC_A]`` + ``[OPTION_X]``가 함께 기록되는 경우가 있다.

    이 함수는 그 관계를 ``assy_variants``에서 자동 학습해 weld에 적용한다.
    따라서 panel 후보가 이미 겹수와 정확히 맞더라도, weld branch 자체가
    다른 사양 전용이면 먼저 제외할 수 있다.

    반환:
        True  : 현재 사양에 명시적으로 대응
        False : 다른 단일 사양에 명시적으로 대응
        None  : 근거 없음 또는 서로 다른 사양 근거가 섞여 있어 모호함
    """

    if (
        not weld_name
        or not specs
        or not weld_context
        or not assy_variants
    ):
        return None

    req_token, _observed = _requested_spec_token(
        spec_name,
        specs,
    )
    req_token = normalize_part_no(req_token)

    if not req_token:
        return None

    aliases = _option_marker_spec_token_map(
        specs,
        assy_variants,
    )

    if not aliases:
        return None

    inferred_tokens = set()

    for rec in (
        (weld_context or {}).get(
            weld_name,
            (),
        )
        or ()
    ):
        if not isinstance(rec, dict):
            continue

        for marker in _explicit_bracket_labels_from_record(rec):
            token = aliases.get(marker)
            if token:
                inferred_tokens.add(token)

    if len(inferred_tokens) != 1:
        # 근거 없음 또는 서로 다른 사양 marker가 섞이면 기존 로직으로 폴백.
        return None

    return req_token == next(iter(inferred_tokens))


def _filter_panel_variants_by_structure(
    panels,
    spec_name,
    specs,
    assy_variants=None,
):
    """같은 physical slot의 specification variant를 Type402로 선택.

    기존의 단순 품번 suffix 방식은 사용하지 않는다.

    같은 slot:
        동일 physical base
        + 거의 동일 distance
        + 동일 signed stack vector

    선택:
        1) 사양표에 physical part 직접 qty>0
        2) 현재 사양 Type402 branch에서 존재
        3) 가장 작은/구체적인 branch
        4) immediate parent가 현재 사양 token 포함

    동점이면 모두 유지한다.
    최종 조합에서 두 개가 동시에 들어가는 것은
    _combo_has_variant_collision()이 막는다.
    """

    panels = list(
        panels or ()
    )

    if (
        len(panels) < 2
        or not assy_variants
    ):
        return panels

    # -------------------------------------------------------
    # physical slot grouping
    # -------------------------------------------------------

    groups = []
    consumed = set()

    for i, panel in enumerate(panels):

        if i in consumed:
            continue

        group = [panel]
        consumed.add(i)

        for j in range(
            i + 1,
            len(panels),
        ):

            if j in consumed:
                continue

            if _same_physical_variant_slot(
                panel,
                panels[j],
            ):
                group.append(
                    panels[j]
                )
                consumed.add(j)

        groups.append(group)

    result = []

    table = (
        specs.get(
            spec_name,
            {},
        )
        if specs
        else {}
    )

    # -------------------------------------------------------
    # slot마다 구조 근거 평가
    # -------------------------------------------------------

    for group in groups:

        if len(group) == 1:
            result.extend(group)
            continue

        ranked = []

        for order, panel in enumerate(
            group
        ):

            pn = getattr(
                panel,
                "part_number",
                "",
            )

            direct = _direct_spec_qty(
                table,
                pn,
            )

            # 사양표에 physical part 자체가 0이면 확실한 제외
            if (
                direct is not None
                and direct <= 0
            ):
                continue

            specificity = (
                _requested_branch_specificity(
                    pn,
                    spec_name,
                    specs,
                    assy_variants,
                )
            )

            immediate_match = (
                _immediate_branch_token_match(
                    pn,
                    spec_name,
                    specs,
                    assy_variants,
                )
            )

            rank = (
                # 직접 사양표 positive
                0
                if (
                    direct is not None
                    and direct > 0
                )
                else 1,

                # 요청 사양 구조 branch 존재
                0
                if specificity is not None
                else 1,

                # 작은 branch 우선
                (
                    specificity
                    if specificity is not None
                    else 10**9
                ),

                # immediate parent 요청 token
                -immediate_match,

                # 원본 순서
                order,
            )

            ranked.append(
                (
                    rank,
                    panel,
                )
            )

        # 구조 데이터가 이상해서 전부 사라지는 false-negative 방지
        if not ranked:
            result.extend(group)
            continue

        ranked.sort(
            key=lambda item:
                item[0]
        )

        # 마지막 order를 빼고 비교.
        # 구조 근거가 완전히 같은 후보는 모두 유지.
        best_core = (
            ranked[0][0][:-1]
        )

        winners = [
            panel
            for rank, panel
            in ranked
            if rank[:-1] == best_core
        ]

        result.extend(winners)

    return result


# ---------------------------------------------------------------------------
# structure combo variant 보정
# ---------------------------------------------------------------------------

def _structure_part_sibling_members(
    part_number,
    spec_name,
    specs,
    assy_to_parts=None,
    assy_variants=None,
):
    """structure combo의 part와 같은 structural sibling의 members."""

    part = normalize_part_no(
        part_number
    )

    req_token, observed_tokens = (
        _requested_spec_token(
            spec_name,
            specs,
        )
    )

    if (
        not part
        or not req_token
        or not observed_tokens
    ):
        return set()

    part_token = None

    for tok in sorted(
        observed_tokens,
        key=len,
        reverse=True,
    ):

        if (
            part.endswith(tok)
            and len(part) > len(tok)
        ):
            part_token = tok
            break

    if not part_token:
        return set()

    stem = part[:-len(part_token)]

    sibling_key = (
        stem
        + req_token
    )

    members = set()

    for mapping in (
        assy_variants or {},
        assy_to_parts or {},
    ):

        for raw_key in mapping:

            if (
                normalize_part_no(
                    raw_key
                )
                != sibling_key
            ):
                continue

            sets = _variant_member_sets(
                raw_key,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
            )

            for vals in sets:
                members.update(vals)

            break

    return members


def _resolve_structure_combo_for_spec(
    panels,
    combo,
    spec_name,
    specs,
    assy_to_parts=None,
    assy_variants=None,
    weld_name=None,
    weld_context=None,
):
    table = specs.get(spec_name)

    if table is None:
        return []

    by_part = {}

    for panel in panels or ():

        key = normalize_part_no(
            getattr(
                panel,
                "part_number",
                "",
            )
        )

        if key:
            by_part.setdefault(
                key,
                [],
            ).append(panel)

    used_panel_ids = set()
    resolved = []
    changed = False

    for raw_part in combo:

        raw_key = normalize_part_no(
            raw_part
        )

        exact_qty = get_spec_part_qty(
            table,
            raw_part,
            assy_to_parts=assy_to_parts,
            assy_variants=assy_variants,
            candidate_parts=combo,
            spec_name=spec_name,
            specs=specs,
        )

        if (
            exact_qty is not None
            and int(exact_qty or 0) > 0
        ):

            exact_choices = [
                panel
                for panel
                in by_part.get(
                    raw_key,
                    (),
                )
                if id(panel)
                not in used_panel_ids
            ]

            if not exact_choices:
                return []

            exact_choices.sort(
                key=_panel_distance
            )

            chosen = (
                exact_choices[0]
            )

            if _combo_has_variant_collision(
                resolved
                + [chosen]
            ):
                return []

            resolved.append(chosen)

            used_panel_ids.add(
                id(chosen)
            )

            continue

        sibling_members = (
            _structure_part_sibling_members(
                raw_part,
                spec_name,
                specs,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
            )
        )

        if not sibling_members:
            return []

        ranked = []

        for member in sibling_members:

            for panel in (
                by_part.get(
                    member,
                    (),
                )
            ):

                if (
                    id(panel)
                    in used_panel_ids
                ):
                    continue

                direct = (
                    _direct_spec_qty(
                        table,
                        panel.part_number,
                    )
                )

                qty = get_spec_part_qty(
                    table,
                    panel.part_number,
                    assy_to_parts=
                        assy_to_parts,
                    assy_variants=
                        assy_variants,
                    candidate_parts=[
                        p.part_number
                        for p in panels
                    ],
                    spec_name=
                        spec_name,
                    specs=specs,
                )

                if (
                    direct is not None
                    and direct <= 0
                ):
                    continue

                if (
                    qty is not None
                    and int(qty or 0)
                    <= 0
                ):
                    continue

                (
                    context_score,
                    context_positive,
                ) = (
                    structural_context
                    .combo_context_score(
                        [panel],
                        weld_name,
                        weld_context,
                        table,
                        assy_variants,
                    )
                )

                rank = (
                    0
                    if (
                        direct is not None
                        and direct > 0
                    )
                    else 1,

                    0
                    if (
                        qty is not None
                        and int(qty or 0)
                        > 0
                    )
                    else 1,

                    0
                    if context_positive
                    else 1,

                    -float(
                        context_score
                        or 0.0
                    ),

                    _panel_distance(
                        panel
                    ),
                )

                ranked.append(
                    (
                        rank,
                        panel,
                    )
                )

        if not ranked:
            return []

        ranked.sort(
            key=lambda item:
                item[0]
        )

        if (
            len(ranked) > 1
            and ranked[0][0]
            == ranked[1][0]
        ):
            return []

        chosen = ranked[0][1]

        if _combo_has_variant_collision(
            resolved
            + [chosen]
        ):
            return []

        resolved.append(chosen)

        used_panel_ids.add(
            id(chosen)
        )

        if (
            normalize_part_no(
                chosen.part_number
            )
            != raw_key
        ):
            changed = True

    if (
        not changed
        or len(resolved)
        != len(combo)
    ):
        return []

    score = _surface_combo_score(
        resolved,
        spec_name,
        specs,
        assy_to_parts=
            assy_to_parts,
        assy_variants=
            assy_variants,
        weld_name=weld_name,
        weld_context=weld_context,
    )

    return (
        resolved
        if score[0]
        else []
    )


def _combo_spec_score(
    combo,
    spec_name,
    specs,
    assy_to_parts=None,
    assy_variants=None,
):
    table = specs.get(spec_name)

    if table is None:
        return True, 0, 0

    need = Counter(
        normalize_part_no(x)
        for x in combo
        if normalize_part_no(x)
    )

    known_positive = 0
    unknown = 0

    for raw_part in combo:

        qty = get_spec_part_qty(
            table,
            raw_part,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            candidate_parts=combo,
            spec_name=spec_name,
            specs=specs,
        )

        if qty is None:
            unknown += 1
            continue

        key = normalize_part_no(
            raw_part
        )

        if (
            int(qty or 0)
            < need[key]
        ):
            return (
                False,
                0,
                unknown,
            )

        if int(qty or 0) > 0:
            known_positive += 1

    return (
        True,
        known_positive,
        unknown,
    )


# ---------------------------------------------------------------------------
# direct Type402 조합 선택
# ---------------------------------------------------------------------------

def choose_structure_combo_for_spec(
    panels,
    spec_name,
    specs,
    expected_count=None,
    assy_to_parts=None,
    assy_variants=None,
    weld_name=None,
    weld_context=None,
):
    combos = _parse_structure_combos(
        panels,
        expected_count=
            expected_count,
    )

    if not combos:
        return None

    if (
        expected_count is None
        or expected_count <= 0
    ):

        candidates = []

        for order, combo in enumerate(
            combos
        ):

            selected = _panels_for_combo(
                panels,
                combo,
            )

            if not selected:
                continue

            if _combo_has_variant_collision(
                selected
            ):
                continue

            (
                valid,
                known_positive,
                unknown,
            ) = _combo_spec_score(
                combo,
                spec_name,
                specs,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
            )

            if valid:
                candidates.append(
                    (
                        -known_positive,
                        unknown,
                        order,
                        selected,
                    )
                )

        if not candidates:
            return []

        candidates.sort(
            key=lambda item:
                (
                    item[0],
                    item[1],
                    item[2],
                )
        )

        return candidates[0][3]

    candidates = []

    for order, combo in enumerate(
        combos
    ):

        anchors = _panels_for_combo(
            panels,
            combo,
        )

        if not anchors:
            continue

        if _combo_has_variant_collision(
            anchors
        ):
            continue

        (
            valid,
            known_positive,
            unknown,
        ) = _combo_spec_score(
            combo,
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
        )

        if not valid:

            resolved = (
                _resolve_structure_combo_for_spec(
                    panels,
                    combo,
                    spec_name,
                    specs,
                    assy_to_parts=
                        assy_to_parts,
                    assy_variants=
                        assy_variants,
                    weld_name=
                        weld_name,
                    weld_context=
                        weld_context,
                )
            )

            if (
                resolved
                and len(resolved)
                == expected_count
                and not
                _combo_has_variant_collision(
                    resolved
                )
            ):

                score = (
                    _surface_combo_score(
                        resolved,
                        spec_name,
                        specs,
                        assy_to_parts=
                            assy_to_parts,
                        assy_variants=
                            assy_variants,
                        weld_name=
                            weld_name,
                        weld_context=
                            weld_context,
                    )
                )

                (
                    ok,
                    direct_pos,
                    structural_pos,
                    context_pos,
                    context_score,
                    combo_unknown,
                    distance_sum,
                ) = score

                if ok:
                    candidates.append(
                        (
                            1,
                            -direct_pos,
                            -structural_pos,
                            -context_pos,
                            -context_score,
                            combo_unknown,
                            distance_sum,
                            order,
                            0,
                            resolved,
                        )
                    )

            continue

        missing = (
            expected_count
            - len(anchors)
        )

        if missing < 0:
            continue

        if missing == 0:

            if _combo_has_variant_collision(
                anchors
            ):
                continue

            candidates.append(
                (
                    0,
                    -known_positive,
                    unknown,
                    0,
                    0.0,
                    order,
                    anchors,
                )
            )

            continue

        anchor_ids = {
            id(panel)
            for panel in anchors
        }

        remaining = [
            panel
            for panel in panels
            if id(panel)
            not in anchor_ids
        ]

        if len(remaining) < missing:
            continue

        for (
            sub_order,
            extra,
        ) in enumerate(
            combinations(
                remaining,
                missing,
            )
        ):

            combined = (
                list(anchors)
                + list(extra)
            )

            if _combo_has_variant_collision(
                combined
            ):
                continue

            score = _surface_combo_score(
                combined,
                spec_name,
                specs,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
                weld_name=weld_name,
                weld_context=weld_context,
            )

            (
                ok,
                direct_pos,
                structural_pos,
                context_pos,
                context_score,
                combo_unknown,
                distance_sum,
            ) = score

            if not ok:
                continue

            candidates.append(
                (
                    1,
                    -direct_pos,
                    -structural_pos,
                    -context_pos,
                    -context_score,
                    combo_unknown,
                    distance_sum,
                    order,
                    sub_order,
                    combined,
                )
            )

    if not candidates:
        return []

    def _candidate_key(item):

        if item[0] == 0:
            return (
                0,
                item[1],
                0,
                0,
                0.0,
                item[2],
                item[4],
                item[5],
                0,
            )

        return item[:-1]

    candidates.sort(
        key=_candidate_key
    )

    return candidates[0][-1]


# ---------------------------------------------------------------------------
# geometry scoring
# ---------------------------------------------------------------------------

def _direct_spec_qty(
    spec_map,
    part_number,
):
    """사양표에 physical part 자체가 직접 존재할 때 qty."""

    if (
        not spec_map
        or not part_number
    ):
        return None

    p_norm = normalize_part_no(
        part_number
    )

    for key, value in spec_map.items():

        if (
            normalize_part_no(key)
            != p_norm
        ):
            continue

        try:
            return int(value or 0)

        except (TypeError, ValueError):
            return 0

    return None


def _panel_support_rank(panel):
    try:
        return int(
            getattr(
                panel,
                "support_rank",
                0,
            )
            or 0
        )

    except (TypeError, ValueError):
        return 0


def _combo_surface_support(
    combo_panels,
):
    ranks = [
        _panel_support_rank(panel)
        for panel
        in combo_panels
    ]

    if not ranks:
        return 0, 0, 0

    return (
        min(ranks),
        sum(
            1
            for rank in ranks
            if rank >= 3
        ),
        sum(ranks),
    )


def _combo_stack_axis_penalty(
    combo_panels,
):
    vectors = []
    missing = 0

    for panel in combo_panels:

        vector = _panel_stack_vector(
            panel
        )

        if vector is None:
            missing += 1
            continue

        vectors.append(vector)

    if len(vectors) < 2:
        return (
            missing,
            0.0,
        )

    penalty = 0.0
    pairs = 0

    for i in range(len(vectors)):

        for j in range(
            i + 1,
            len(vectors),
        ):

            dot = abs(
                sum(
                    a * b
                    for a, b
                    in zip(
                        vectors[i],
                        vectors[j],
                    )
                )
            )

            dot = max(
                0.0,
                min(
                    1.0,
                    dot,
                ),
            )

            penalty += (
                1.0
                - dot
            )

            pairs += 1

    return (
        missing,
        penalty / pairs
        if pairs
        else 0.0,
    )


def _surface_combo_score(
    combo_panels,
    spec_name,
    specs,
    assy_to_parts=None,
    assy_variants=None,
    weld_name=None,
    weld_context=None,
):
    """geometry 후보 조합의 사양 적합도."""

    if _combo_has_variant_collision(
        combo_panels
    ):
        return (
            False,
            0,
            0,
            0,
            0.0,
            0,
            0.0,
        )

    table = specs.get(spec_name)

    if table is None:
        return (
            True,
            0,
            0,
            0,
            0.0,
            0,
            sum(
                _panel_distance(panel)
                for panel
                in combo_panels
            ),
        )

    need = Counter(
        normalize_part_no(
            panel.part_number
        )
        for panel
        in combo_panels
        if normalize_part_no(
            panel.part_number
        )
    )

    direct_positive = 0
    structural_positive = 0
    unknown = 0

    for panel in combo_panels:

        pn = panel.part_number
        key = normalize_part_no(pn)

        direct = _direct_spec_qty(
            table,
            pn,
        )

        qty = get_spec_part_qty(
            table,
            pn,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            candidate_parts=[
                p.part_number
                for p
                in combo_panels
            ],
            spec_name=spec_name,
            specs=specs,
        )

        if (
            direct is not None
            and direct <= 0
        ):
            return (
                False,
                0,
                0,
                0,
                0.0,
                0,
                0.0,
            )

        if qty is None:
            unknown += 1
            continue

        if (
            int(qty or 0)
            < need[key]
        ):
            return (
                False,
                0,
                0,
                0,
                0.0,
                unknown,
                0.0,
            )

        if (
            direct is not None
            and direct > 0
        ):
            direct_positive += 1

        elif int(qty or 0) > 0:
            structural_positive += 1

    (
        context_score,
        context_positive,
    ) = (
        structural_context
        .combo_context_score(
            combo_panels,
            weld_name,
            weld_context,
            table,
            assy_variants,
        )
    )

    distance_sum = sum(
        _panel_distance(panel)
        for panel
        in combo_panels
    )

    return (
        True,
        direct_positive,
        structural_positive,
        context_positive,
        context_score,
        unknown,
        distance_sum,
    )


# ---------------------------------------------------------------------------
# geometry 후보 조합 선택
# ---------------------------------------------------------------------------

def choose_surface_combo_for_spec(
    panels,
    spec_name,
    specs,
    expected_count=None,
    assy_to_parts=None,
    assy_variants=None,
    weld_name=None,
    weld_context=None,
):
    panels = list(
        panels or ()
    )

    table = specs.get(
        spec_name,
        {},
    )

    if (
        expected_count is None
        or expected_count <= 0
    ):
        return None

    if len(panels) < expected_count:
        return None

    if len(panels) == expected_count:

        if _combo_has_variant_collision(
            panels
        ):
            return []

        score = _surface_combo_score(
            panels,
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            weld_name=weld_name,
            weld_context=weld_context,
        )

        ok = score[0]

        if (
            ok
            and not
            structural_context
            .combo_covers_weld_families(
                panels,
                weld_name,
                weld_context,
                table,
                assy_variants,
            )
        ):
            ok = False

        return (
            panels
            if ok
            else []
        )

    # -------------------------------------------------------
    # 명시적 0 제거
    # -------------------------------------------------------

    prefiltered = []

    candidate_parts = [
        panel.part_number
        for panel in panels
    ]

    for panel in panels:

        qty = get_spec_part_qty(
            table,
            panel.part_number,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            candidate_parts=
                candidate_parts,
            spec_name=spec_name,
            specs=specs,
        )

        if qty == 0:
            continue

        prefiltered.append(panel)

    if (
        len(prefiltered)
        < expected_count
    ):
        return []

    if (
        len(prefiltered)
        == expected_count
    ):

        if _combo_has_variant_collision(
            prefiltered
        ):
            return []

        score = _surface_combo_score(
            prefiltered,
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            weld_name=weld_name,
            weld_context=weld_context,
        )

        ok = score[0]

        if (
            ok
            and not
            structural_context
            .combo_covers_weld_families(
                prefiltered,
                weld_name,
                weld_context,
                table,
                assy_variants,
            )
        ):
            ok = False

        return (
            prefiltered
            if ok
            else []
        )

    # -------------------------------------------------------
    # 후보 과다 방지
    # -------------------------------------------------------

    search_pool = prefiltered

    if len(search_pool) > 14:

        ranked = []

        pool_parts = [
            panel.part_number
            for panel
            in search_pool
        ]

        for order, panel in enumerate(
            search_pool
        ):

            qty = get_spec_part_qty(
                table,
                panel.part_number,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
                candidate_parts=
                    pool_parts,
                spec_name=
                    spec_name,
                specs=specs,
            )

            direct = _direct_spec_qty(
                table,
                panel.part_number,
            )

            rank = (
                0
                if (
                    direct is not None
                    and direct > 0
                )
                else 1,

                0
                if (
                    qty is not None
                    and qty > 0
                )
                else 1,

                _panel_distance(
                    panel
                ),

                order,
            )

            ranked.append(
                (
                    rank,
                    panel,
                )
            )

        ranked.sort(
            key=lambda item:
                item[0]
        )

        keep = min(
            len(ranked),
            max(
                expected_count + 8,
                12,
            ),
        )

        search_pool = [
            panel
            for _, panel
            in ranked[:keep]
        ]

    # -------------------------------------------------------
    # N겹 조합 탐색
    # -------------------------------------------------------

    candidates = []

    for order, combo in enumerate(
        combinations(
            search_pool,
            expected_count,
        )
    ):

        if _combo_has_variant_collision(
            combo
        ):
            continue

        score = _surface_combo_score(
            combo,
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            weld_name=weld_name,
            weld_context=weld_context,
        )

        (
            valid,
            direct_pos,
            structural_pos,
            context_pos,
            context_score,
            unknown,
            distance_sum,
        ) = score

        if not valid:
            continue

        if not (
            structural_context
            .combo_covers_weld_families(
                combo,
                weld_name,
                weld_context,
                table,
                assy_variants,
            )
        ):
            continue

        max_distance = max(
            (
                _panel_distance(panel)
                for panel
                in combo
            ),
            default=0.0,
        )

        branch_redundancy = (
            structural_context
            .combo_branch_redundancy(
                combo,
                assy_variants,
            )
        )

        (
            min_support,
            face_count,
            support_sum,
        ) = _combo_surface_support(
            combo
        )

        (
            stack_missing,
            stack_axis_penalty,
        ) = _combo_stack_axis_penalty(
            combo
        )

        candidates.append(
            (
                unknown,

                max_distance,
                distance_sum,

                -min_support,
                -face_count,
                -support_sum,

                stack_missing,
                stack_axis_penalty,

                branch_redundancy,

                -context_pos,
                -context_score,

                -direct_pos,
                -structural_pos,

                order,

                list(combo),
            )
        )

    if not candidates:
        return []

    candidates.sort(
        key=lambda item:
            item[:-1]
    )

    return candidates[0][-1]


# ---------------------------------------------------------------------------
# 단순 geometry filter fallback
# ---------------------------------------------------------------------------

def filter_geometry_for_spec(
    panels,
    spec_map,
    spec_name=None,
    specs=None,
    assy_to_parts=None,
    assy_variants=None,
    expected_count=None,
):
    used = Counter()
    selected = []
    unknown = []

    candidate_parts = [
        panel.part_number
        for panel in panels
        if getattr(
            panel,
            "part_number",
            None,
        )
    ]

    for panel in panels:

        qty = get_spec_part_qty(
            spec_map,
            panel.part_number,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
            candidate_parts=
                candidate_parts,
            spec_name=spec_name,
            specs=specs,
        )

        if qty is None:
            unknown.append(panel)
            continue

        allowed = int(qty or 0)

        if allowed <= 0:
            continue

        p_key = normalize_part_no(
            panel.part_number
        )

        if (
            used[p_key]
            >= allowed
        ):
            continue

        if _combo_has_variant_collision(
            selected
            + [panel]
        ):
            continue

        selected.append(panel)
        used[p_key] += 1

    if expected_count is None:

        for panel in unknown:
            if not _combo_has_variant_collision(
                selected + [panel]
            ):
                selected.append(panel)

        return selected

    slots = max(
        0,
        expected_count
        - len(selected),
    )

    if slots:

        for panel in unknown:

            if (
                len(selected)
                >= expected_count
            ):
                break

            if _combo_has_variant_collision(
                selected
                + [panel]
            ):
                continue

            selected.append(panel)

    if (
        len(selected)
        > expected_count
    ):
        selected = selected[
            :expected_count
        ]

    return selected


# ---------------------------------------------------------------------------
# 최종 사양별 판넬 선택
# ---------------------------------------------------------------------------

def choose_panels_for_spec(
    panels,
    spec_name,
    specs,
    expected_count=None,
    assy_to_parts=None,
    assy_variants=None,
    weld_name=None,
    weld_context=None,
):
    """용접점 후보에서 현재 사양의 실제 판넬 조합을 선택.

    v8.5 핵심:
        - WELD family 구조 활용
        - Type402 ASSY descendant 활용
        - 단품 suffix == 사양 suffix 가정 제거
        - 동일 physical slot variant 최대 1개
        - 구조상 애매하면 geometry fallback
    """

    table = specs.get(
        spec_name,
        {},
    )

    # -------------------------------------------------------
    # WELD branch 자체의 사양 applicability
    # -------------------------------------------------------

    weld_applicable = (
        structural_context
        .weld_applicable_to_spec(
            weld_name,
            spec_name,
            specs,
            weld_context,
        )
    )

    # v8.8:
    # weld ancestor에 사양 token이 직접 없고 option marker만 있는 경우,
    # 같은 도면의 panel/ASSY Type402 branch에서 marker -> spec token 관계를
    # 자동 학습해 한 번 더 판정한다. 특정 옵션명/사양명은 하드코딩하지 않는다.
    if weld_applicable is None:
        weld_applicable = (
            _weld_option_marker_compatibility(
                weld_name,
                spec_name,
                specs,
                weld_context,
                assy_variants,
            )
        )

    if weld_applicable is False:
        return (
            [],
            "WELD_BRANCH_NOT_APPLICABLE",
        )

    rel_panels = [
        panel
        for panel in panels
        if panel.is_rel_surface
    ]

    geometry_panels = [
        panel
        for panel in panels
        if not panel.is_rel_surface
    ]

    # -------------------------------------------------------
    # v8.5
    #
    # 기존:
    # structural_context.filter_panel_sibling_variants(...)
    #
    # 삭제.
    #
    # 단품 품번 suffix를 현재 사양 suffix와 직접 비교하지 않고
    # 실제 Type402 구조 branch를 사용한다.
    # -------------------------------------------------------

    # -------------------------------------------------------
    # v8.7: 명시적 Type402 branch를 후보 개수와 무관하게 선필터
    #
    # 예전 same-slot variant 필터는 000/060 후보가 동시에 있을 때는
    # 올바르게 하나를 골랐지만, 반대 사양 전용 panel이 singleton으로
    # 들어오면 그대로 통과할 수 있었다.
    #
    # physical leaf suffix를 사양 suffix와 비교하지 않고, [SPEC] 형태의
    # 명시적 Type402 branch label만 강한 제외 근거로 사용한다.
    # -------------------------------------------------------

    (
        geometry_panels,
        explicit_branch_removed,
    ) = (
        _filter_explicit_branch_incompatible_panels(
            geometry_panels,
            spec_name,
            specs,
            assy_variants=
                assy_variants,
        )
    )

    geometry_panels = (
        _filter_panel_variants_by_structure(
            geometry_panels,
            spec_name,
            specs,
            assy_variants=
                assy_variants,
        )
    )

    # -------------------------------------------------------
    # WELD-AAAAA&BBBBB family 기반 ASSY context
    # -------------------------------------------------------

    (
        geometry_panels,
        weld_assy_applied,
        _weld_families,
        _weld_assy_keys,
    ) = (
        structural_context
        .filter_panels_by_weld_assy_context(
            geometry_panels,
            weld_name,
            weld_context,
            table,
            assy_variants,
            expected_count=
                expected_count,
        )
    )

    # -------------------------------------------------------
    # 명시적 반대 branch를 제거한 결과 예상 겹수를 더 이상 채울 수 없으면
    # 해당 사양에는 존재하지 않는 용접점으로 본다.
    #
    # 이 검사는 explicit branch 제거가 실제로 있었을 때만 적용한다.
    # 따라서 구조 label이 없는 기존 도면이나 64200 family fallback 동작에는
    # 영향을 주지 않는다.
    # -------------------------------------------------------

    if (
        explicit_branch_removed
        and expected_count is not None
    ):
        required_geometry = max(
            0,
            expected_count
            - len(rel_panels),
        )

        if (
            len(geometry_panels)
            < required_geometry
        ):
            return (
                [],
                (
                    "MIXED_NOT_APPLICABLE"
                    if rel_panels
                    else "NO_SPEC_MATCH"
                ),
            )

    # -------------------------------------------------------
    # REL_SURFACE only
    # -------------------------------------------------------

    if (
        rel_panels
        and not geometry_panels
    ):

        ok, _ = check_combo(
            [
                panel.part_number
                for panel
                in rel_panels
            ],
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
        )

        if ok:
            return (
                rel_panels,
                "REL_SURFACE",
            )

        return (
            [],
            "REL_SURFACE_NOT_APPLICABLE",
        )

    # -------------------------------------------------------
    # geometry only
    # -------------------------------------------------------

    if (
        not rel_panels
        and geometry_panels
    ):

        structure_selected = (
            choose_structure_combo_for_spec(
                geometry_panels,
                spec_name,
                specs,
                expected_count=
                    expected_count,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
                weld_name=
                    weld_name,
                weld_context=
                    weld_context,
            )
        )

        if structure_selected:

            if not _combo_has_variant_collision(
                structure_selected
            ):
                return (
                    structure_selected,
                    "SPEC_GEOMETRY",
                )

        surface_selected = (
            choose_surface_combo_for_spec(
                geometry_panels,
                spec_name,
                specs,
                expected_count=
                    expected_count,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
                weld_name=
                    weld_name,
                weld_context=
                    weld_context,
            )
        )

        if surface_selected is not None:
            selected = surface_selected

        else:
            selected = (
                filter_geometry_for_spec(
                    geometry_panels,
                    table,
                    spec_name=
                        spec_name,
                    specs=specs,
                    assy_to_parts=
                        assy_to_parts,
                    assy_variants=
                        assy_variants,
                    expected_count=
                        expected_count,
                )
            )

        if not selected:
            return (
                [],
                "NO_SPEC_MATCH",
            )

        if _combo_has_variant_collision(
            selected
        ):
            return (
                [],
                "NO_SPEC_MATCH",
            )

        if (
            expected_count is not None
            and len(selected)
            != expected_count
        ):

            if (
                len(selected)
                != len(geometry_panels)
            ):
                return (
                    [],
                    "NO_SPEC_MATCH",
                )

        return (
            selected,
            "SPEC_GEOMETRY",
        )

    # -------------------------------------------------------
    # REL_SURFACE + geometry mixed
    # -------------------------------------------------------

    if (
        rel_panels
        and geometry_panels
    ):

        remaining = None

        if expected_count is not None:
            remaining = max(
                0,
                expected_count
                - len(rel_panels),
            )

        structure_selected = (
            choose_structure_combo_for_spec(
                geometry_panels,
                spec_name,
                specs,
                expected_count=
                    remaining,
                assy_to_parts=
                    assy_to_parts,
                assy_variants=
                    assy_variants,
                weld_name=
                    weld_name,
                weld_context=
                    weld_context,
            )
        )

        if not structure_selected:

            surface_selected = (
                choose_surface_combo_for_spec(
                    geometry_panels,
                    spec_name,
                    specs,
                    expected_count=
                        remaining,
                    assy_to_parts=
                        assy_to_parts,
                    assy_variants=
                        assy_variants,
                    weld_name=
                        weld_name,
                    weld_context=
                        weld_context,
                )
            )

            if surface_selected is not None:
                selected_geom = (
                    surface_selected
                )

            else:
                selected_geom = (
                    filter_geometry_for_spec(
                        geometry_panels,
                        table,
                        spec_name=
                            spec_name,
                        specs=specs,
                        assy_to_parts=
                            assy_to_parts,
                        assy_variants=
                            assy_variants,
                        expected_count=
                            remaining,
                    )
                )

        else:
            selected_geom = (
                structure_selected
            )

        combined = (
            rel_panels
            + selected_geom
        )

        if _combo_has_variant_collision(
            combined
        ):
            return (
                [],
                "MIXED_NOT_APPLICABLE",
            )

        if (
            expected_count is not None
            and len(combined)
            != expected_count
        ):

            if (
                len(selected_geom)
                != len(geometry_panels)
            ):
                return (
                    [],
                    "MIXED_NOT_APPLICABLE",
                )

        ok, _ = check_combo(
            [
                panel.part_number
                for panel
                in combined
            ],
            spec_name,
            specs,
            assy_to_parts=
                assy_to_parts,
            assy_variants=
                assy_variants,
        )

        if ok:
            return (
                combined,
                "MIXED",
            )

        return (
            [],
            "MIXED_NOT_APPLICABLE",
        )

    return (
        [],
        "NO_PANELS",
    )


# ---------------------------------------------------------------------------
# 용접점 x 전체 사양 커버리지 진단
# ---------------------------------------------------------------------------

_COVERAGE_SUCCESS_REASONS = frozenset(
    {
        "REL_SURFACE",
        "SPEC_GEOMETRY",
        "MIXED",
    }
)


def _coverage_int(value):
    if value in (
        None,
        "",
    ):
        return None

    try:
        return int(
            float(
                str(value).strip()
            )
        )

    except (
        TypeError,
        ValueError,
    ):
        return None


def _coverage_identity(
    point,
    meta=None,
):
    meta = meta or {}

    raw = str(
        meta.get(
            "weld_point_no"
        )
        or ""
    ).strip()

    if raw:
        return raw

    name = str(
        getattr(
            point,
            "weld_name",
            "",
        )
        or getattr(
            point,
            "weld_no",
            "",
        )
        or ""
    ).strip()

    if not name:
        return ""

    match = re.search(
        r"(\d+(?:\.\d+)?"
        r"(?:\s*\(\d+\))?)\s*$",
        name,
    )

    if not match:
        return name

    return re.sub(
        r"\s*\(\d+\)\s*$",
        "",
        match.group(1),
    ).strip()


def _coverage_label(
    point,
    weld_point_no_value,
):
    name = str(
        getattr(
            point,
            "weld_name",
            "",
        )
        or ""
    ).strip()

    if name:

        parts = name.split("_")

        if len(parts) >= 2:

            prev = (
                parts[-2]
                .strip()
            )

            if prev:

                if weld_point_no_value:
                    return (
                        f"{prev}_"
                        f"{weld_point_no_value}"
                    )

                return name

    return (
        weld_point_no_value
        or name
        or str(
            getattr(
                point,
                "weld_no",
                "",
            )
            or ""
        )
    )


def check_weld_spec_coverage(
    all_points,
    specs,
    assy_to_parts=None,
    assy_variants=None,
    weld_context=None,
    weld_metadata=None,
):
    """전체 용접점이 최소 한 사양에서 정상 매칭되는지 검사."""

    specs = specs or {}

    spec_names = list(
        specs.keys()
    )

    metadata = (
        weld_metadata
        or {}
    )

    unique = {}
    duplicate_counts = Counter()

    for point in all_points or ():

        point_name = str(
            getattr(
                point,
                "weld_name",
                "",
            )
            or ""
        )

        if isinstance(
            metadata,
            dict,
        ):
            meta = metadata.get(
                point_name,
                {},
            )
        else:
            meta = {}

        identity = (
            _coverage_identity(
                point,
                meta,
            )
        )

        if not identity:
            identity = (
                point_name
                or str(
                    getattr(
                        point,
                        "weld_no",
                        "",
                    )
                    or ""
                )
            )

        duplicate_counts[
            identity
        ] += 1

        if identity not in unique:
            unique[identity] = (
                point,
                meta,
            )

    details = {}
    uncovered = []
    covered_count = 0

    for (
        identity,
        pair,
    ) in unique.items():

        point, meta = pair

        expected_count = (
            _coverage_int(
                (meta or {}).get(
                    "overlap_expected"
                )
            )
        )

        reasons = {}
        matched_specs = []

        for spec_name in spec_names:

            selected, reason = (
                choose_panels_for_spec(
                    point.panels,
                    spec_name,
                    specs,
                    expected_count=
                        expected_count,
                    assy_to_parts=
                        assy_to_parts,
                    assy_variants=
                        assy_variants,
                    weld_name=(
                        getattr(
                            point,
                            "weld_name",
                            "",
                        )
                        or getattr(
                            point,
                            "weld_no",
                            "",
                        )
                        or ""
                    ),
                    weld_context=
                        weld_context,
                )
            )

            reasons[
                spec_name
            ] = reason

            if (
                selected
                and reason
                in _COVERAGE_SUCCESS_REASONS
            ):
                matched_specs.append(
                    spec_name
                )

        covered = bool(
            matched_specs
        )

        if covered:
            covered_count += 1

        item = {
            "weld_point_no":
                identity,

            "weld_name":
                getattr(
                    point,
                    "weld_name",
                    "",
                )
                or "",

            "label":
                _coverage_label(
                    point,
                    identity,
                ),

            "overlap_expected":
                expected_count,

            "covered":
                covered,

            "matched_specs":
                matched_specs,

            "reasons":
                reasons,

            "duplicate_count":
                duplicate_counts[
                    identity
                ],
        }

        details[
            identity
        ] = item

        if not covered:
            uncovered.append(item)

    total = len(unique)

    uncovered_count = (
        total
        - covered_count
    )

    if total:
        rate = round(
            covered_count
            / total
            * 100.0,
            2,
        )
    else:
        rate = 100.0

    return {
        "total_welds":
            total,

        "covered_welds":
            covered_count,

        "uncovered_welds":
            uncovered_count,

        "coverage_rate":
            rate,

        "uncovered":
            uncovered,

        "details":
            details,

        "specs":
            spec_names,
    }


def format_weld_spec_coverage_log(
    coverage,
    include_reasons=True,
):
    if not coverage:
        return ""

    lines = [
        "========== 용접점 사양 커버리지 ==========",

        (
            "도면 전체 고유 용접점 : "
            f"{coverage.get('total_welds', 0)}"
        ),

        (
            "최소 1개 사양 매칭    : "
            f"{coverage.get('covered_welds', 0)}"
        ),

        (
            "전체 사양 미매칭      : "
            f"{coverage.get('uncovered_welds', 0)}"
        ),

        (
            "커버리지              : "
            f"{coverage.get('coverage_rate', 0):.2f} %"
        ),
    ]

    uncovered = (
        coverage.get(
            "uncovered"
        )
        or []
    )

    if not uncovered:

        lines.append("")

        lines.append(
            "[OK] 모든 도면 용접점이 "
            "최소 1개 사양에서 정상 매칭되었습니다."
        )

        return "\n".join(lines)

    lines.append("")
    lines.append(
        "[완전 미매칭 용접점]"
    )

    for item in uncovered:

        lines.append(
            "- "
            + str(
                item.get("label")
                or item.get(
                    "weld_point_no"
                )
                or item.get(
                    "weld_name"
                )
            )
        )

        if include_reasons:

            for (
                spec_name,
                reason,
            ) in (
                item.get(
                    "reasons"
                )
                or {}
            ).items():

                lines.append(
                    f"    {spec_name}"
                    f" : {reason}"
                )

    return "\n".join(lines)