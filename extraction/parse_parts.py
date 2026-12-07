# -*- coding: utf-8 -*-
"""트리 덤프(_tree.csv)의 파라미터에서 부품 품번·재질·두께를 뽑는다.

실제 도면에서 재질·두께는 트리 노드가 아니라 파라미터 이름에 들어있다:

    71574P9000_EXTN-RR C/LAMP HSG, LH _SGACUD P60/P60 0.7T
    └ 품번    └ 품명                  └계열 └재질          └두께

파싱을 매크로(VBScript)에서 하려다 실패해서 파이썬으로 옮겼다.
문자열 처리는 여기서 하는 게 고치기도 쉽고 확인도 빠르다.

사용법:
    python extraction/parse_parts.py <_parts.csv 또는 _tree.csv> [출력CSV]
"""
import csv
import os
import re
import sys
from collections import OrderedDict

# 도면마다 구분자가 다르다. 두 가지를 다 받는다.
#   71574P9000_EXTN-RR C/LAMP HSG, LH _SGACUD P60/P60 0.7T   재질과 두께 사이가 공백
#   71872XB000_SPRC340_0.7T                                  밑줄
#   71655IB000__SGACC__0.8t                                  밑줄 여러 개, 소문자 t
#   716E4XB000___SPCC_1.0T                                   품번에 영문자
#
# 그래서 이름을 뒤에서부터 벗겨낸다.
#   1) 끝의 "숫자 + T" 를 떼어 두께로 삼고
#   2) 남은 부분에서 첫 밑줄 앞을 품번, 마지막 밑줄 뒤를 재질로 본다
# 두께 추출 정규식: 맨 끝의 숫자+T 또는 T+숫자 (소문자 t, 공백, _in/_out 허용)
THICKNESS_RE = re.compile(
    # v8.3: 두께 표기가 문자열의 '끝'에 있다는 가정을 제거한다.
    # 일부 CATIA 이름은 ``..._0.9T_PNL-DASH``처럼 두께 뒤에 품명/설명
    # suffix가 더 붙는다. 기존 끝-anchor 때문에 이런 실제 판넬이 통째로
    # parse 실패하여 geometry 후보에서 빠질 수 있었다.
    #
    # 숫자+T / T+숫자 자체만 일반적으로 찾고, parse()에서 문자열 내 마지막
    # 두께 표기를 사용한다. 1.4t1, 0.8t (LH)1 같은 인스턴스 suffix도
    # 두께 숫자 자체에는 영향을 주지 않는다. 특정 품번/재질/사양 하드코딩 없음.
    r'(?:[\s_]*(?P<thickness>\d+(?:\.\d+)?)\s*[Tt]|[\s_]*[Tt]\s*(?P<thickness_pre>\d+(?:\.\d+)?))',
    re.IGNORECASE
)

# 품번 추출 정규식: 숫자 3자리 + 영숫자/하이픈, 뒤에 _in / _out 옵션 포함 (단어 경계 확인)
PART_NO_RE = re.compile(r'^[#\s_]*((?:[A-Za-z0-9\-]+_)?\d{3}[0-9A-Za-z\-]+?(?:_(?:in|out))?)(?=[_\s]|$)', re.IGNORECASE)

# 계열 (LH / RH)
SERIES_RE = re.compile(r'\b(LH|RH)\b', re.IGNORECASE)

# 알려진 재질 접두어 패턴 (호환성 및 우선순위 매칭용)
KNOWN_MAT_PREFIXES = (
    'SPFC', 'SGARC', 'SGACC', 'SGACUD', 'SGACEN', 'SGAFC', 'SPCC', 'SPRC',
    'CR', 'DP', 'TRIP', 'JAC', 'HAC', 'GA', 'GI', 'AL', 'EGI', 'HGI',
    'SUS', 'MART', 'HPF', 'MS', 'QP', 'CP', 'TWIP'
)

# 도금량 표기 패턴 (예: 60-60, P60-P60, 60/60, P60/P60, 45-45, GA, GI, G-A 등)
COATING_RE = re.compile(r'^(?:P?\d+[\-/]P?\d+|\d+[\-/]\d+|GA|GI|G-A|EGI|HDG)$', re.IGNORECASE)

# 부품 명칭 키워드 (강종이 아닌 품명/위치 단어 목록)
PART_NAME_KEYWORDS = {
    'BRKT', 'ASSY', 'PNL', 'EXTN', 'LH', 'RH', 'SIDE', 'DAMPER', 'REINF',
    'MBR', 'CTR', 'INR', 'OTR', 'UPR', 'LWR', 'FR', 'RR', 'FLR', 'COMPL',
    'FINAL', 'HSG', 'LAMP', 'PILLAR', 'ROOF', 'COWL', 'FDR', 'DOOR', 'HOOD', 'TAIL',
    'EXTN-RR', 'EXTN-FR', 'INR-CTR', 'OTR-CTR', 'UPR-CTR', 'LWR-CTR'
}

# 범용 강종 정규식 (영문 2~6자리 + 숫자 0~4자리 + 세부등급 영숫자)
GENERIC_MAT_RE = re.compile(r'^[A-Za-z]{2,6}\d{0,4}[A-Za-z0-9]*$')

# 계산 결과 파생 이름 - 원본 부품이 아니므로 제외
DERIVED_PREFIX = ('Result of ', 'Result (', 'Offset of ', 'Offset (', 'Copy of ')
SUFFIX_NOISE = ('.Renamed', '의 결과', '의결과')


def clean(name):
    s = str(name).strip()
    for pre in DERIVED_PREFIX:
        if s.startswith(pre):
            idx = s.find(' of ')
            s = s[idx + 4:] if idx >= 0 else s
            s = s.strip()
    for suf in SUFFIX_NOISE:
        if suf in s:
            s = s.split(suf)[0].strip()
            
    # 복제된 인스턴스 뒤에 붙는 '(2)', '(3)' 등 제거
    s = re.sub(r'\(\d+\)$', '', s).strip()
    # 상위 경로 표기나 접두사 기호 정리
    s = re.sub(r'^[#\\/\s]+', '', s).strip()
    return s


def parse(name):
    """
    판넬 이름 하나 -> dict 또는 None(부품이 아님).
    규칙:
      - 품번: 71517P9000 (또는 _in / _out 포함)
      - 재질: SPFC590, SGACC, SGACUD P60-P60, SGARC340 60-60 등 (재질명 + 도금정보 범용 추출)
      - 두께: 1.2 (숫자 float, T 제외)
    """
    s = clean(name)
    if not s or s.startswith('STRUCTURAL') or s.startswith('Symmetry') or s.startswith('[PTG]'):
        return None

    # 1. 두께 추출
    # 이름 중간에 두께가 있고 뒤에 설명 suffix가 이어지는 형식도 있으므로
    # 가장 뒤쪽의 두께 표기를 실제 panel thickness로 사용한다.
    thickness_matches = list(THICKNESS_RE.finditer(s))
    if not thickness_matches:
        return None
    m_thick = thickness_matches[-1]

    thk_val = m_thick.group('thickness') or m_thick.group('thickness_pre')
    if not thk_val:
        return None
    thickness = float(thk_val)
    head = s[:m_thick.start()].rstrip(' _')

    # 2. 품번 추출
    m_pno = PART_NO_RE.match(head)
    if not m_pno:
        # 혹시 'Final_71517P9000...' 처럼 접두어가 붙어있는 경우
        m_pno_sub = re.search(r'(\d{3}[0-9A-Za-z\-]+(?:_(?:in|out)\b)?)', head)
        if not m_pno_sub:
            return None
        part_no = m_pno_sub.group(1)
        head = head[m_pno_sub.start():]
    else:
        part_no = m_pno.group(1)

    # 3. 품번 이후 남은 문자열에서 [재질명] + [도금정보] 범용 추출
    rest = head[len(part_no):].strip(' _')
    tokens = [t.strip(' ,;') for t in re.split(r'[_\s]+', rest) if t.strip(' ,;')]

    material = ''

    # 3-1. 1차 시도: 알려진 강종 접두어 매칭
    for idx, tok in enumerate(tokens):
        tok_clean = re.sub(r'[^A-Za-z0-9]', '', tok).upper()
        if any(tok_clean.startswith(p) for p in KNOWN_MAT_PREFIXES):
            mat_name = tok
            if idx + 1 < len(tokens):
                next_tok = tokens[idx + 1]
                if COATING_RE.match(next_tok):
                    material = f"{mat_name} {next_tok}"
                    break
            material = mat_name
            break

    # 3-2. 2차 시도: 두께 직전(뒤쪽)에서부터 역방향으로 범용 강종 정규식 매칭
    if not material and tokens:
        # 마지막 토큰이 도금 정보인 경우: 바로 앞 토큰 + 마지막 토큰 결합
        if len(tokens) >= 2 and COATING_RE.match(tokens[-1]):
            cand = tokens[-2]
            cand_clean = re.sub(r'[^A-Za-z0-9]', '', cand).upper()
            if cand_clean not in PART_NAME_KEYWORDS and GENERIC_MAT_RE.match(cand_clean):
                material = f"{cand} {tokens[-1]}"

        if not material:
            for tok in reversed(tokens):
                tok_clean = re.sub(r'[^A-Za-z0-9]', '', tok).upper()
                if tok_clean in PART_NAME_KEYWORDS or tok.upper() in PART_NAME_KEYWORDS:
                    continue
                if GENERIC_MAT_RE.match(tok_clean) and len(tok_clean) >= 2:
                    material = tok
                    break

    if not material:
        return None

    series = SERIES_RE.search(s)
    return {
        'part_no': part_no,
        'series': series.group(1).upper() if series else '',
        'material': re.sub(r'\s+', ' ', material).strip(),
        'thickness': thickness,
        'raw_name': s,
    }


def open_out(path):
    """결과 CSV를 연다. 엑셀 등에서 열려 있어 잠겨 있으면(PermissionError)
    _2, _3 ... 을 붙인 새 이름으로 넘어간다 - dump_tree.CATScript의
    OpenOut과 같은 방식이다."""
    root, ext = os.path.splitext(path)
    for i in range(1, 21):
        candidate = path if i == 1 else f'{root}_{i}{ext}'
        try:
            return open(candidate, 'w', encoding='utf-8-sig', newline=''), candidate
        except PermissionError:
            continue
    raise SystemExit(f'출력 파일을 만들 수 없습니다: {path}\n'
                      f'이전 결과 CSV가 엑셀 등에서 열려 있으면 닫고 다시 실행하세요.')


def read_dump(path):
    """_parts.csv(파라미터만) 또는 _tree.csv(트리 전체) 어느 쪽이든 읽는다.

    둘 다 파라미터 이름을 담고 있다. _tree.csv는 구조 조사용이라 크고,
    _parts.csv면 충분하므로 굳이 트리를 남겨두지 않아도 되게 했다.
    """
    for encoding in ('utf-16', 'utf-8-sig', 'cp949'):
        try:
            with open(path, encoding=encoding, newline='') as f:
                rows = list(csv.DictReader(f))
            if rows and 'name' in rows[0]:
                # 트리 덤프면 파라미터 행만 골라낸다
                if 'node_type' in rows[0]:
                    rows = [r for r in rows if r.get('node_type') == 'Parameter']
                return rows
        except (UnicodeError, UnicodeDecodeError):
            continue
    raise SystemExit(f'읽을 수 없습니다: {path}')


def main(dump_path, out_path=None):
    params = read_dump(dump_path)
    print(f'파라미터 {len(params)}개')

    found = OrderedDict()      # 품번 -> 정보 (중복 제거)
    conflicts = []

    for r in params:
        info = parse(r['name'])
        if info is None:
            continue
        key = info['part_no']
        if key in found:
            prev = found[key]
            if (prev['material'], prev['thickness']) != (info['material'], info['thickness']):
                conflicts.append((key, prev, info))
            continue
        found[key] = info

    print(f'부품 {len(found)}개 추출\n')
    for info in found.values():
        print(f"  {info['part_no']:14s} {info['series']:3s} {info['material']:22s} {info['thickness']}mm")

    if conflicts:
        print(f'\n[경고] 같은 품번인데 재질·두께가 다른 경우 {len(conflicts)}건')
        for key, a, b in conflicts:
            print(f"  {key}: {a['material']} {a['thickness']} / {b['material']} {b['thickness']}")

    if out_path:
        f, saved_path = open_out(out_path)
        with f:
            w = csv.DictWriter(f, fieldnames=['part_no', 'series', 'material',
                                              'thickness', 'raw_name'])
            w.writeheader()
            w.writerows(found.values())
        print(f'\n저장: {saved_path}')
        # 실제로 쓴 경로를 돌려준다 - 잠겨 있으면 _2 로 바뀌므로 호출부가
        # 다음 단계에 넘길 때 이 값을 써야 한다. CLI 동작에는 영향 없다.
        return saved_path
    return None


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
