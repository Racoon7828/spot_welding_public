# -*- coding: utf-8 -*-
"""IGES Type402 구조 문맥 점수화.

특정 차종/품번/옵션/그룹 이름을 하드코딩하지 않는다.
Weld가 속한 Type402 ancestor와 사양표에서 활성인 ASSY branch의 ancestor를
현재 도면에서 자동 학습한 토큰 빈도(IDF)로 비교한다.

직접적인 구조 문맥이 없으면 빈 점수를 반환하므로 기존 사양표+geometry 로직으로
자동 폴백한다. 이 모듈은 "MULTI_LINK", "CTBA", "COMMON", XB/XC/XF 같은
도메인 문자열을 전혀 알지 못한다.
"""
from __future__ import annotations

import math
import re
from collections import Counter, defaultdict

_TOKEN_RE = re.compile(r"[A-Z0-9]{2,}", re.I)

def _tokens(text):
    s = str(text or "").upper()
    # 문자/숫자 경계를 분리해 OPTION17, XF000 같은 표현도 일반 토큰으로 처리.
    s = re.sub(r"([A-Z])([0-9])", r"\1 \2", s)
    s = re.sub(r"([0-9])([A-Z])", r"\1 \2", s)
    return {t for t in _TOKEN_RE.findall(s) if len(t) >= 2 and not t.isdigit()}



def _norm_spec_fragment(value):
    return re.sub(r"[^A-Z0-9]+", "", str(value or "").upper())


def observed_spec_tokens(specs):
    """사양명에서 프로젝트 고유 variant 토큰을 자동 수집한다.

    예를 들어 ``12345-A100``/``12345-B200``이면 A100/B200이 된다.
    특정 차종이나 XB/XC/XF 같은 문자열을 코드에 넣지 않는다.
    """
    out = set()
    for raw in (specs or {}):
        text = str(raw or '').strip()
        if not text:
            continue
        parts = [_norm_spec_fragment(x) for x in re.split(r"[\s\-_/\\]+", text) if str(x).strip()]
        if len(parts) >= 2 and len(parts[-1]) >= 2:
            out.add(parts[-1])
    return out


def requested_spec_token(spec_name, specs):
    tokens = observed_spec_tokens(specs)
    text = str(spec_name or '').strip()
    parts = [_norm_spec_fragment(x) for x in re.split(r"[\s\-_/\\]+", text) if str(x).strip()]
    if len(parts) >= 2 and parts[-1] in tokens:
        return parts[-1], tokens
    norm = _norm_spec_fragment(spec_name)
    for tok in sorted(tokens, key=len, reverse=True):
        if norm.endswith(tok) and len(norm) > len(tok):
            return tok, tokens
    return None, tokens



def filter_panel_sibling_variants(panels, spec_name, specs):
    """현재 사양 토큰과 같은 physical-base sibling이 있으면 다른 variant를 제거한다.

    예를 들어 사양표에서 관측된 토큰이 ``A100/B200``이고 동일한 physical
    base의 ``12345A100``/``12345B200`` 후보가 동시에 존재할 때, 현재 사양이
    A100이면 A100 후보만 남긴다. 어떤 토큰 문자열이나 품번 자리값도
    하드코딩하지 않고 *현재 사양표의 사양명*에서 variant 토큰을 학습한다.

    안전 규칙:
      - 현재 requested token과 같은 sibling이 실제 후보에 있을 때만 제거한다.
      - requested sibling이 없으면 다른 variant를 임의로 버리지 않는다.
      - variant token으로 끝나지 않는 품번은 그대로 유지한다.
    """
    original = list(panels or ())
    requested, observed = requested_spec_token(spec_name, specs)
    if not requested or not observed or len(original) < 2:
        return original

    tokens = sorted({_norm_spec_fragment(t) for t in observed if t},
                    key=len, reverse=True)
    parsed = []
    groups = defaultdict(list)
    for idx, panel in enumerate(original):
        pn = _norm_spec_fragment(getattr(panel, 'part_number', ''))
        tok = None
        base = None
        for candidate in tokens:
            if candidate and pn.endswith(candidate) and len(pn) > len(candidate):
                tok = candidate
                base = pn[:-len(candidate)]
                break
        parsed.append((idx, panel, base, tok))
        if base and tok:
            groups[base].append((idx, tok))

    drop = set()
    for base, members in groups.items():
        member_tokens = {tok for _, tok in members}
        # requested variant가 실제 후보에 있는 sibling 집합만 exact-filter 한다.
        if requested not in member_tokens or len(member_tokens) < 2:
            continue
        for idx, tok in members:
            if tok != requested:
                drop.add(idx)

    if not drop:
        return original
    return [panel for idx, panel, _base, _tok in parsed if idx not in drop]


def _canonical_group_name(value):
    """Type402 복제 인스턴스 접미사만 제거한 그룹명.

    ``GROUP``/``GROUP(2)``/``GROUP(3)(0)``처럼 좌우 또는 복제 과정에서
    번호 접미사만 달라진 그룹을 같은 구조 그룹으로 본다. 문자열 의미를
    해석하거나 특정 그룹명을 하드코딩하지 않는다.
    """
    s = str(value or "").strip().upper()
    # 끝에 연속해서 붙은 OCC/CATIA 인스턴스 번호만 제거한다.
    # 중간의 괄호/숫자는 보존해 과도한 병합을 피한다.
    return re.sub(r"(?:\(\d+\))+\s*$", "", s).strip()


def _record_variant_tokens(rec, observed_tokens):
    if not isinstance(rec, dict) or not observed_tokens:
        return set()
    hay = []
    hay.extend(rec.get('ancestors', ()) or ())
    hay.extend(rec.get('branch_group_names', ()) or ())
    norm = ' '.join(_norm_spec_fragment(x) for x in hay if x)
    return {tok for tok in observed_tokens if tok and tok in norm}


def inferred_group_variant_tokens(weld_name, weld_context, observed_tokens):
    """같은 canonical weld 그룹의 명시적 사양 토큰을 안전하게 상속한다.

    현재 weld 자체에는 사양 토큰이 없지만, 같은 canonical 1차 ancestor
    그룹의 다른 복제본/반대편 기록이 *모두 동일한 사양 토큰 집합*을
    명시한다면 그 제한을 보완한다. 서로 다른 토큰 집합이 관측되면
    모호하므로 아무 것도 추론하지 않는다.
    """
    if not weld_context or not observed_tokens:
        return set()

    target_groups = set()
    for rec in (weld_context or {}).get(weld_name, ()) or ():
        if not isinstance(rec, dict):
            continue
        ancestors = rec.get('ancestors', ()) or ()
        if ancestors:
            group = _canonical_group_name(ancestors[0])
            if group:
                target_groups.add(group)
    if not target_groups:
        return set()

    explicit_sets = set()
    for _other_weld, records in (weld_context or {}).items():
        for rec in records or ():
            if not isinstance(rec, dict):
                continue
            ancestors = rec.get('ancestors', ()) or ()
            if not ancestors:
                continue
            if _canonical_group_name(ancestors[0]) not in target_groups:
                continue
            toks = frozenset(_record_variant_tokens(rec, observed_tokens))
            if toks:
                explicit_sets.add(toks)

    # 같은 그룹에 XB/XC 공용과 XF 전용처럼 서로 다른 제한이 존재하면
    # 어느 쪽을 상속해야 하는지 알 수 없으므로 강한 판정을 하지 않는다.
    if len(explicit_sets) != 1:
        return set()
    return set(next(iter(explicit_sets)))


def weld_variant_tokens(weld_name, weld_context, observed_tokens):
    """용접점의 *조상/branch 이름*에 명시된 사양 토큰만 반환한다.

    weld 이름 자체나 판넬 품번은 보지 않는다. 따라서 같은 위치의 사양별
    복제 geometry를 임의 해석하지 않고, Type402가 명시한 branch 정보만
    강한 제외 근거로 사용한다.
    """
    if not observed_tokens:
        return set()
    hay = []
    for rec in (weld_context or {}).get(weld_name, ()) or ():
        if not isinstance(rec, dict):
            continue
        hay.extend(rec.get('ancestors', ()) or ())
        hay.extend(rec.get('branch_group_names', ()) or ())
    norm = ' '.join(_norm_spec_fragment(x) for x in hay if x)
    return {tok for tok in observed_tokens if tok and tok in norm}


def weld_applicable_to_spec(weld_name, spec_name, specs, weld_context):
    """현재 weld branch가 지정 사양에 적용되는지 판정한다.

    반환값:
      * ``True``  : branch에 요청 사양 토큰이 명시되어 있음
      * ``False`` : 다른 관측 사양 토큰만 명시되어 있어 명확히 배타적임
      * ``None``  : 사양 토큰이 없는 공용/미상 branch라 기존 로직으로 폴백

    모든 토큰은 현재 사양표의 시트명에서 자동 학습한다.
    """
    requested, tokens = requested_spec_token(spec_name, specs)
    if not requested or not tokens or not weld_name or not weld_context:
        return None
    branch_tokens = weld_variant_tokens(weld_name, weld_context, tokens)
    if branch_tokens:
        return requested in branch_tokens

    # 현재 복제/반대편 branch 이름에는 사양 토큰이 생략됐어도, 동일한
    # canonical weld 그룹의 다른 기록들이 모두 같은 제한을 명시하면
    # 그 제한을 안전하게 보완한다. 모호한 그룹은 None으로 폴백한다.
    inferred_tokens = inferred_group_variant_tokens(
        weld_name, weld_context, tokens
    )
    if not inferred_tokens:
        return None
    return requested in inferred_tokens

def _record_tokens(rec):
    if not isinstance(rec, dict):
        return set()
    values = [rec.get("name", "")]
    values.extend(rec.get("ancestors", ()) or ())
    values.extend(rec.get("branch_group_names", ()) or ())
    out = set()
    for value in values:
        out.update(_tokens(value))
    return out

def _weld_tokens(weld_name, weld_context):
    out = set()
    for rec in (weld_context or {}).get(weld_name, ()) or ():
        if not isinstance(rec, dict):
            continue
        for value in rec.get("ancestors", ()) or ():
            out.update(_tokens(value))
        for value in rec.get("branch_group_names", ()) or ():
            out.update(_tokens(value))
    return out

def _idf(assy_variants):
    docs = []
    for records in (assy_variants or {}).values():
        for rec in records or ():
            toks = _record_tokens(rec)
            if toks:
                docs.append(toks)
    if not docs:
        return {}
    df = Counter()
    for doc in docs:
        df.update(doc)
    n = len(docs)
    return {token: math.log((n + 1.0) / (count + 1.0)) + 1.0
            for token, count in df.items()}

def _norm_part(value):
    # spec_filter와 동일한 normalization. 순환 import를 피하기 위해 로컬 구현.
    return re.sub(r"[\s\-_]+", "", str(value or "")).upper()

def active_branch_records(spec_map, assy_variants):
    """현재 사양표에서 qty>0인 ASSY의 exact Type402 branch를 반환."""
    out = []
    for assy, raw_qty in (spec_map or {}).items():
        try:
            qty = int(raw_qty or 0)
        except (TypeError, ValueError):
            qty = 0
        if qty <= 0:
            continue
        key = _norm_part(assy)
        for rec in (assy_variants or {}).get(key, ()) or ():
            if isinstance(rec, dict):
                out.append(rec)
    return out



def _active_assy_keys(spec_map):
    """현재 사양에서 수량이 1 이상인 ASSY/부품 key를 정규화해 반환한다."""
    out = []
    for raw_key, raw_qty in (spec_map or {}).items():
        try:
            qty = int(raw_qty or 0)
        except (TypeError, ValueError):
            qty = 0
        if qty <= 0:
            continue
        key = _norm_part(raw_key)
        if key:
            out.append(key)
    return out


def _known_assy_family_stems(spec_map, assy_variants):
    """현재 사양의 활성 ASSY와 IGES assy_variants가 공유하는 5자리 family stem.

    프로젝트의 기존 IGES 구조 파서는 5+5 자동차 품번 구조를 사용한다.
    특정 품번 값은 전혀 사용하지 않고, 실제 사양표/도면에 동시에 존재하는
    활성 ASSY key의 앞 5자리만 family로 학습한다.
    """
    variants = {_norm_part(k) for k in (assy_variants or {}) if _norm_part(k)}
    stems = set()
    for key in _active_assy_keys(spec_map):
        if len(key) < 10:
            continue
        # exact key가 가장 강한 증거. 구조 파서가 base+variant key를 만든 경우만
        # family stem으로 승격해 일반 부품 품번의 우연한 앞 5자리 오인을 막는다.
        if key in variants:
            stems.add(key[:5])
    return stems


def weld_assy_families(weld_name, weld_context, spec_map, assy_variants):
    """용접점 조상 Type402의 ``AAAAA&BBBBB`` 관계에서 ASSY family를 찾는다.

    ``WELD-`` 같은 고정 문자열의 존재 여부는 사용하지 않는다. 현재 사양표에서
    활성이고 IGES assy_variants에도 실제 존재하는 5자리 family들만 후보로 만든 뒤,
    용접점의 가까운 조상 이름에서 ``&``로 연결된 서로 다른 family가 2개 이상
    동시에 확인될 때만 강한 구조 관계로 인정한다.
    """
    stems = _known_assy_family_stems(spec_map, assy_variants)
    if len(stems) < 2 or not weld_context:
        return []

    records = (weld_context or {}).get(weld_name, ()) or ()
    for rec in records:
        if not isinstance(rec, dict):
            continue
        # iges_structure.py가 가까운 조상 순서로 저장한다.
        for raw_name in (rec.get('ancestors', ()) or ()):
            text = str(raw_name or '')
            if '&' not in text:
                continue
            pieces = [x for x in text.split('&') if str(x).strip()]
            found = []
            for piece in pieces:
                norm_piece = _norm_part(piece)
                matches = [stem for stem in stems if stem and stem in norm_piece]
                # 한 조각에서 여러 family가 동시에 잡히면 모호하므로 사용하지 않는다.
                if len(matches) == 1 and matches[0] not in found:
                    found.append(matches[0])
            if len(found) >= 2:
                return found
    return []


def active_weld_assy_family_parts(weld_name, weld_context, spec_map, assy_variants):
    """현재 사양의 WELD ASSY family별 descendant 단품 집합을 반환한다.

    반환값은 ``(family_parts, families, matched_keys)``.
    ``family_parts``는 ``{family: {part_no, ...}}`` 형태다.

    한 family의 구조 메타데이터가 불완전하더라도 다른 family에서 이미 확인된
    exact variant 정보를 버리지 않는다. 즉 all-or-nothing fallback을 하지 않는다.
    """
    families = weld_assy_families(
        weld_name, weld_context, spec_map, assy_variants
    )
    if len(families) < 2:
        return {}, [], []

    active_keys = _active_assy_keys(spec_map)
    variant_keys = {_norm_part(k): k for k in (assy_variants or {})}
    out = {}
    matched_keys = []

    for family in families:
        requested = [k for k in active_keys if k.startswith(family) and len(k) >= 10]
        family_keys = [k for k in requested if k in variant_keys]

        # 압축 #Final 이름/구버전 metadata에서도 현재 활성 suffix와 같은 variant를 찾는다.
        if not family_keys and requested:
            requested_suffix = {k[-5:] for k in requested}
            family_keys = [k for k in variant_keys
                           if k.startswith(family) and len(k) >= 10
                           and k[-5:] in requested_suffix]

        # exact variant를 못 찾은 family는 비워 두되, 다른 family 결과는 유지한다.
        family_parts = set()
        for key in family_keys:
            raw_key = variant_keys.get(key, key)
            for rec in (assy_variants or {}).get(raw_key, ()) or ():
                if not isinstance(rec, dict):
                    continue
                for part in rec.get('parts', ()) or ():
                    pn = _norm_part(part)
                    if pn:
                        family_parts.add(pn)
            if key not in matched_keys:
                matched_keys.append(key)

        # IMPORTANT:
        # ASSY variant suffix와 physical leaf part suffix는 같은 의미가 아니다.
        #
        # 예를 들어 현재 ASSY variant와 실제 physical descendant의 품번 suffix가
        # 서로 다를 수 있다. 따라서 leaf 품번의 마지막 5자리를 현재 ASSY suffix와
        # 비교해 제거하면 정상 판넬을 잃을 수 있다.
        #
        # 현재 사양에서 어떤 physical leaf를 쓰는지는 위에서 선택한 exact
        # Type402 ASSY branch의 rec['parts'] 자체가 이미 구조적 근거다.
        # 그러므로 descendant는 suffix로 재필터하지 않고 그대로 유지한다.

        if family_parts:
            out[family] = family_parts

    return out, families, matched_keys


def active_weld_assy_parts(weld_name, weld_context, spec_map, assy_variants):
    """호환용 union 반환. 내부적으로는 family별 exact variant를 유지한다."""
    family_parts, families, matched_keys = active_weld_assy_family_parts(
        weld_name, weld_context, spec_map, assy_variants
    )
    allowed = set().union(*family_parts.values()) if family_parts else set()
    return allowed, families, matched_keys


def filter_panels_by_weld_assy_context(panels, weld_name, weld_context,
                                       spec_map, assy_variants,
                                       expected_count=None):
    """WELD ASSY 관계의 현재 사양 variant descendant를 family별로 적용한다.

    이전 버전처럼 한 family가 비었다고 전체 필터를 취소하지 않는다.
    확인된 family는 exact variant로 제한하고, 미확정 family에 대해서만 원래 후보를
    남긴다. 반환값은 기존과 동일한 ``(panels, applied, families, active_keys)``.
    """
    original = list(panels or ())
    family_parts, families, matched_keys = active_weld_assy_family_parts(
        weld_name, weld_context, spec_map, assy_variants
    )
    if not family_parts:
        return original, False, families, matched_keys

    known_union = set().union(*family_parts.values())

    # IGES의 모든 variant descendant union을 만들어 '이 패널은 어느 known family에
    # 속하는가'를 판별한다. 현재 사양 exact descendant가 아니면 그 family에서는 제외.
    all_family_union = set()
    norm_variants = {_norm_part(k): v for k, v in (assy_variants or {}).items()}
    for family in families:
        for key, records in norm_variants.items():
            if not key.startswith(family):
                continue
            for rec in records or ():
                if not isinstance(rec, dict):
                    continue
                for part in rec.get('parts', ()) or ():
                    pn = _norm_part(part)
                    if pn:
                        all_family_union.add(pn)

    filtered = []
    for panel in original:
        pn = _norm_part(getattr(panel, 'part_number', ''))
        if pn in known_union:
            filtered.append(panel)
            continue
        # known WELD family의 다른 사양 sibling이면 확실히 제거.
        if pn in all_family_union:
            continue
        # 어느 family인지 구조상 판별 불가능한 후보는 미확정 family fallback용으로 유지.
        filtered.append(panel)

    # 필터가 실제로 아무것도 바꾸지 않았으면 applied=False.
    changed = len(filtered) != len(original)
    return filtered, changed or bool(known_union), families, matched_keys


def combo_covers_weld_families(combo_panels, weld_name, weld_context, spec_map, assy_variants):
    """조합이 구조상 확인된 모든 WELD ASSY family를 최소 1장씩 포함하는지 확인."""
    family_parts, families, _ = active_weld_assy_family_parts(
        weld_name, weld_context, spec_map, assy_variants
    )
    if len(families) < 2 or not family_parts:
        return True
    combo = {_norm_part(getattr(p, 'part_number', '')) for p in combo_panels}
    # metadata가 실제로 확인된 family에 대해서만 coverage를 강제한다.
    for fam, parts in family_parts.items():
        if not (combo & parts):
            return False
    return True


def panel_context_scores(weld_name, weld_context, spec_map, assy_variants):
    """{정규화 품번: 구조문맥 점수}.

    점수는 특정 단어 의미가 아니라 "현재 도면에서 이 weld ancestor와
    활성 ASSY branch ancestor가 얼마나 특이하게 겹치는가"만 본다.
    """
    wt = _weld_tokens(weld_name, weld_context)
    if not wt or not assy_variants:
        return {}

    idf = _idf(assy_variants)
    scores = defaultdict(float)
    for rec in active_branch_records(spec_map, assy_variants):
        rt = _record_tokens(rec)
        shared = wt & rt
        if not shared:
            continue
        score = sum(idf.get(token, 1.0) for token in shared)
        score /= max(1.0, math.sqrt(len(rt)))
        for part in rec.get("parts", ()) or ():
            key = _norm_part(part)
            if key:
                scores[key] = max(scores[key], score)
    return dict(scores)

def combo_context_score(combo_panels, weld_name, weld_context, spec_map, assy_variants):
    scores = panel_context_scores(
        weld_name, weld_context, spec_map, assy_variants
    )
    if not scores:
        return 0.0, 0
    values = [scores.get(_norm_part(getattr(p, "part_number", "")), 0.0)
              for p in combo_panels]
    return sum(values), sum(v > 0 for v in values)


def _part_branch_paths(part_number, assy_variants):
    """판넬 하나가 속한 구조 ancestor 경로들을 canonical name 집합으로 반환.

    특정 그룹명/차종명은 해석하지 않는다. 동일한 상위 구조를 공유하는 판넬은
    경로 집합의 중복도가 높아지고, 서로 다른 조립 branch에 속한 판넬은 낮아진다.
    """
    key = _norm_part(part_number)
    out = []
    for rec in (assy_variants or {}).get(key, ()) or ():
        if not isinstance(rec, dict):
            continue
        # alias key가 있을 수 있으므로 실제 parts에 해당 품번이 들어있는 기록을 우선.
        parts = {_norm_part(x) for x in (rec.get('parts', ()) or ())}
        if parts and key not in parts:
            continue
        names = []
        names.extend(rec.get('ancestors', ()) or ())
        names.extend(rec.get('branch_group_names', ()) or ())
        path = set()
        for name in names:
            c = _canonical_group_name(name)
            if not c:
                continue
            # leaf 자신의 #Final_<품번> 같은 노드는 branch 구분에 도움이 안 되므로 제외.
            if key and key in _norm_part(c):
                continue
            path.add(c)
        if path:
            out.append(path)
    return out


def _part_branch_similarity(part_a, part_b, assy_variants):
    """두 판넬의 구조 branch 유사도(0~1). 가능한 경로쌍 중 최대 Jaccard."""
    paths_a = _part_branch_paths(part_a, assy_variants)
    paths_b = _part_branch_paths(part_b, assy_variants)
    best = 0.0
    for a in paths_a:
        for b in paths_b:
            union = a | b
            if not union:
                continue
            best = max(best, len(a & b) / float(len(union)))
    return best


def combo_branch_redundancy(combo_panels, assy_variants):
    """조합 내부 판넬들이 같은 구조 branch에 과도하게 몰린 정도.

    실제 적층 용접은 서로 다른 조립 branch의 판넬이 만나는 경우가 많으므로,
    geometry가 사실상 동률인 후보들 사이에서만 이 값을 tie-breaker로 쓴다.
    값이 낮을수록 서로 다른 구조 경로를 대표한다. 구조 정보가 없으면 0으로
    폴백해 기존 동작을 방해하지 않는다.
    """
    panels = list(combo_panels or ())
    total = 0.0
    for i in range(len(panels)):
        for j in range(i + 1, len(panels)):
            total += _part_branch_similarity(
                getattr(panels[i], 'part_number', ''),
                getattr(panels[j], 'part_number', ''),
                assy_variants,
            )
    return total
