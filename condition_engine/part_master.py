"""② 품번 마스터 - 판넬의 재질·두께를 알아낸다.

CATIA 추출 CSV가 재질·두께를 이미 채워서 주므로 평소에는 그 값을 그대로 쓴다
(source='csv'). 이 모듈은 값이 비어 있을 때를 위한 보완 수단이다.

    1) 추출 CSV의 material/thickness      (source='csv')   - 정상 경로
    2) 부품명에 인코딩된 값 파싱          (source='name')
       65158AA000_SPFC590DP_1.2T  ->  품번 65158AA000 / 재질 SPFC590DP / 두께 1.2mm
    3) 품번 마스터 CSV 조회               (source='master')
    4) 전부 실패 -> 재질/두께 None        (source='unknown') - 임의 추정하지 않는다

4)는 담당자가 확인해야 하는 건이므로, 조용히 넘기지 않고 호출측에서
"재질 확인 필요"로 표시하도록 한다.
"""
import csv
import re
from dataclasses import dataclass
from typing import Optional

# 품번_재질_두께T  (두께 뒤 T/t는 mm 단위 표기)
PART_NAME_RE = re.compile(
    r'^(?P<part_no>[^_]+)_(?P<material>.+)_(?P<thickness>\d+(?:\.\d+)?)[Tt]$'
)


@dataclass(frozen=True)
class PartInfo:
    part_no: str
    material: Optional[str]
    thickness: Optional[float]
    source: str          # 'name' | 'master' | 'unknown'

    @property
    def is_resolved(self) -> bool:
        return self.material is not None and self.thickness is not None


def parse_part_name(name: str) -> PartInfo:
    """부품명 문자열 하나를 PartInfo로 변환. 인코딩 안 된 이름이면 source='unknown'."""
    name = (name or '').strip()
    m = PART_NAME_RE.match(name)
    if m is None:
        # 하드웨어(10217-10000_LH)나 재질 정보 없는 품번(65151AA000) 등
        return PartInfo(part_no=name, material=None, thickness=None, source='unknown')
    return PartInfo(
        part_no=m.group('part_no'),
        material=m.group('material'),
        thickness=float(m.group('thickness')),
        source='name',
    )


def load_part_master(csv_path: str) -> dict:
    """품번 마스터 CSV -> {품번: (재질, 두께)}. 부품명에 정보가 없는 품번을 보완한다."""
    master = {}
    with open(csv_path, encoding='utf-8-sig', newline='') as f:
        for row in csv.DictReader(f):
            part_no = (row.get('part_no') or '').strip()
            material = (row.get('material') or '').strip()
            thickness = (row.get('thickness') or '').strip()
            if part_no and material and thickness:
                master[part_no] = (material, float(thickness))
    return master


def resolve_part(name: str, master: Optional[dict] = None) -> PartInfo:
    """부품명 -> PartInfo. 파싱 실패 시 마스터 조회로 보완."""
    info = parse_part_name(name)
    if info.is_resolved:
        return info
    if master:
        found = master.get(info.part_no)
        if found:
            material, thickness = found
            return PartInfo(info.part_no, material, thickness, source='master')
    return info


def build_master_from_names(names) -> dict:
    """인코딩된 부품명 목록에서 {품번: (재질, 두께)} 마스터를 만든다.

    도면 트리에 인코딩된 이름이 한 번이라도 등장하면, 이후 그 품번이
    맨 품번으로만 나와도 재질·두께를 알 수 있게 된다.
    """
    master = {}
    for name in names:
        info = parse_part_name(name)
        if info.is_resolved:
            master[info.part_no] = (info.material, info.thickness)
    return master
