import os
import re
from collections import OrderedDict
from OCC.Core.BRepExtrema import BRepExtrema_DistShapeShape
try:
    from OCC.Core.BRepExtrema import (
        BRepExtrema_IsVertex,
        BRepExtrema_IsOnEdge,
        BRepExtrema_IsInFace,
    )
except ImportError:
    # 일부 pythonocc-core 빌드는 enum 상수를 모듈 심볼로 노출하지 않을 수 있다.
    # 이 경우 아래 _support_type_name()의 문자열 fallback을 사용한다.
    BRepExtrema_IsVertex = None
    BRepExtrema_IsOnEdge = None
    BRepExtrema_IsInFace = None
from OCC.Core.BRepGProp import brepgprop
from OCC.Core.GProp import GProp_GProps
from OCC.Core.Bnd import Bnd_Box
from OCC.Core.BRepBndLib import brepbndlib
from OCC.Core.gp import gp_Pnt
from OCC.Core.BRepBuilderAPI import BRepBuilderAPI_MakeVertex
from OCC.Core.BRepMesh import BRepMesh_IncrementalMesh
from OCC.Core.IGESControl import IGESControl_Reader
from OCC.Core.IFSelect import IFSelect_RetDone
from OCC.Core.TopoDS import TopoDS_Compound, topods
from OCC.Core.BRep import BRep_Builder, BRep_Tool
from OCC.Core.TopAbs import TopAbs_VERTEX

# extraction/parse_parts import
try:
    from parse_parts import clean, parse
except ImportError:
    import sys
    _here = os.path.dirname(os.path.abspath(__file__))
    sys.path.insert(0, _here)
    from parse_parts import clean, parse

try:
    from iges_structure import build_structure_metadata, combo_matched_parts, combo_resolution_hints
except ImportError:
    from extraction.iges_structure import build_structure_metadata, combo_matched_parts, combo_resolution_hints


def extract_iges_colors(iges_path):
    """
    IGES 파일의 Directory Entry (DE) 및 314 Color Definition Entity를 직접 분석하여
    각 엔티티 및 판넬 이름별 원본 RGB 색상을 빠르고 정확하게 추출.
    """
    colors = {}
    try:
        d_lines = []
        p_lines = []
        # IGES Directory Entry/Parameter Data는 고정 바이트 폭 컬럼 포맷이다
        # (컬럼 73에 D/P 타입 코드, DE 필드는 8바이트씩 등). 예전엔 텍스트
        # 모드로 utf-8/errors='ignore'로 읽었는데, CATIA 한글 export가
        # CP949 등 다른 인코딩으로 판넬/엔티티 이름에 한글을 넣으면 그
        # 바이트가 잘못 디코딩되어 조용히 드롭되면서 그 줄의 컬럼 위치가
        # 밀릴 수 있었다(코드 리뷰에서 지적됨) - D/P 타입 판별이나 숫자
        # 필드 파싱이 엉뚱한 위치를 읽게 됨. 바이너리로 읽어 바이트
        # 오프셋으로 자르면 어떤 인코딩의 한글이 섞여 있어도 컬럼 위치가
        # 절대 안 밀린다 - 색상 관련 필드(타입 번호, RGB 값) 자체는 IGES
        # 스펙상 항상 ASCII 숫자라 안전하게 디코딩된다.
        with open(iges_path, 'rb') as f:
            for line in f:
                s = line[72:73]
                if s == b'D': d_lines.append(line)
                elif s == b'P': p_lines.append(line)

        # 1. Type 314 Color 테이블 구축
        p_color_map = {}
        for i in range(0, len(d_lines), 2):
            d1 = d_lines[i]
            ent_type = int(d1[0:8].decode('ascii', 'ignore').strip() or 0)
            p_ptr = int(d1[8:16].decode('ascii', 'ignore').strip() or 0)
            d_num = i + 1
            # p_ptr==0(포인터 없음)이면 p_ptr-1이 -1이 되어 엉뚱하게
            # p_lines의 마지막 줄을 읽어버리는 조용한 off-by-one이 있었다 -
            # 하한(1 이상)을 같이 체크해야 한다.
            if ent_type == 314 and 1 <= p_ptr <= len(p_lines):
                p_line = p_lines[p_ptr - 1].decode('ascii', 'ignore')
                m = re.search(r'314\s*,\s*([\d\.\-]+)\s*,\s*([\d\.\-]+)\s*,\s*([\d\.\-]+)', p_line)
                if m:
                    r, g, b = float(m.group(1)), float(m.group(2)), float(m.group(3))
                    if r > 1.0 or g > 1.0 or b > 1.0:
                        r, g, b = r / 100.0, g / 100.0, b / 100.0
                    p_color_map[d_num] = (max(0.0, min(1.0, r)), max(0.0, min(1.0, g)), max(0.0, min(1.0, b)))

        # 표준 색상 테이블 (1~8)
        std_colors = {
            1: (0.1, 0.1, 0.1), 2: (0.9, 0.2, 0.2), 3: (0.2, 0.8, 0.2), 4: (0.2, 0.4, 0.9),
            5: (0.9, 0.9, 0.2), 6: (0.9, 0.2, 0.9), 7: (0.2, 0.8, 0.8), 8: (0.8, 0.8, 0.8)
        }

        # 2. DE 번호별 색상 매핑
        de_colors = {}
        for i in range(0, len(d_lines), 2):
            d2 = d_lines[i+1]
            color_field = int(d2[16:24].decode('ascii', 'ignore').strip() or 0)
            d_num = i + 1
            if color_field < 0:
                target_de = -color_field
                if target_de in p_color_map:
                    de_colors[d_num] = p_color_map[target_de]
            elif color_field in std_colors:
                de_colors[d_num] = std_colors[color_field]

        return de_colors
    except Exception as e:
        # 레코드 하나만 깨져도 파일 전체 색상 정보가 조용히 날아가던
        # 부분 - 동작은 그대로(빈 dict 반환, 색상 없이 계속 진행)이고
        # 원인만 콘솔에 남긴다.
        print(f'[extract_iges_colors] 색상 정보 추출 실패(무시하고 계속): {e}')
        return {}


def extract_weld_info(name):
    """
    용접점 이름에서 겹수와 타점번호를 추출하는 엄격하고 정확한 함수.
    WELD_QTR_LWR_SUB_WELD 같은 상위 폴더/서브트리를 완벽하게 제외.
    
    유효한 용접점 예:
      W720_71550_SP6_GN2_0001 -> overlap=2, weld_no=1
      W720_71610_SP6_GN3_0006 -> overlap=3, weld_no=6
      W999_SP2_0001          -> overlap=2, weld_no=1
      W720_71610_SP6_SF3_0089 -> overlap=3, weld_no=89
      W720_71610_SP6_SF4_0090 -> overlap=4, weld_no=90
      W1234_GN4_0142         -> overlap=4, weld_no=142
      SPOT_GN2_0001          -> overlap=2, weld_no=1
      W720_71610_SP6_GN2_0188.1 -> overlap=2, weld_no=188.1
    """
    s = clean(name)
    
    # 1. 상위 폴더/그룹/어셈블리 명칭 확실하게 제외
    folder_keywords = ('SUB_WELD', 'WELD_SUB', 'SYMBOL', 'GROUP', 'GRP', 'SET', 'ASSY', 'PANEL', 'BODY')
    if any(kw in s.upper() for kw in folder_keywords):
        return None
    
    # 2. 판넬 전형적인 키워드가 있으면 용접점이 아님
    if any(s.startswith(p) for p in ('#Final', 'Final', 'Result', 'Offset', '71', '13', '65', '64', '81', '82', '83', '84')):
        if not s.upper().startswith(('W', 'SPOT')):
            return None

    # 3. 표준 용접점 패턴: _[코드][겹수숫자]_[타점번호]
    #    타점번호 뒤의 .1/.2 등 CATIA 인스턴스 번호도 실제 별도 용접점 ID로 보존한다.
    #    GN/SF/SP 등 실제 도면 표기를 모두 겹수 코드로 인식한다.
    #    SF를 빼먹으면 SF3/SF4가 아래 fallback에서 2겹으로 오판되어
    #    Type402 global combo가 잘못 2판넬 조합으로 축소될 수 있다.
    m = re.search(r'[_\s](?:GN|SF|SP|P|겹)([1-6])[_\s]0*(\d+(?:\.\d+)?)$', s, re.IGNORECASE)
    if m:
        overlap = int(m.group(1))
        weld_no = m.group(2)
        return overlap, weld_no
        
    # 4. W 또는 SPOT 접두어 + 겹수 + 타점번호가 모두 명시된 패턴
    #    (예: W720_GN2_0001, SPOT_SP3_0142 등)
    m2 = re.search(r'^(?:W|SPOT)[0-9A-Za-z_\-]+?[_\s](?:GN|SF|SP|P|PLY)([1-6])[_\s\-]0*(\d+(?:\.\d+)?)$', s, re.IGNORECASE)
    if m2:
        overlap = int(m2.group(1))
        weld_no = m2.group(2)
        return overlap, weld_no

    # 5. W + 숫자_타점번호 패턴 (예: W720_0001) - 반드시 끝에 2~5자리 타점 숫자가 있어야 함
    m3 = re.search(r'^W\d+_[0-9A-Za-z_\-]*?0*(\d{2,5}(?:\.\d+)?)$', s, re.IGNORECASE)
    if m3:
        weld_no = m3.group(1).lstrip('0') or '0'
        return 2, weld_no
        
    return None


def _weld_no_sort_key(value):
    """용접점 번호를 숫자 순서로 정렬하되 .1/.2 접미사를 별도 번호로 보존한다.

    예: 0187 < 0187.1 < 0187.2 < 0188. 특정 번호에 의존하지 않는
    일반 규칙이며, 문자열 ID를 float로 바꾸지 않아 .10 같은 접미사도 손실하지 않는다.
    """
    text = str(value or '').strip()
    m = re.fullmatch(r'0*(\d+)(?:\.(\d+))?', text)
    if not m:
        return (10**18, 1, text)
    base = int(m.group(1))
    suffix = m.group(2)
    return (base, 0 if suffix is None else 1, -1 if suffix is None else int(suffix))


class IgesParser:
    def __init__(self, iges_path, max_hit_mm=5.0, progress_callback=None):
        self.iges_path = iges_path
        self.max_hit_mm = max_hit_mm
        self.progress_callback = progress_callback
        
        self.weld_entities = OrderedDict()
        self.panel_entities = OrderedDict()
        self.panel_info_map = {} # part_no -> parsed info dict
        self.panel_colors = {}   # part_name/label -> (r, g, b)
        
        self.panels_data = [] # Stores dicts with panel info, shape, bbox
        self.results = []
        
        self.reader = IGESControl_Reader()
        self.model = None
        self.structure_metadata = {}

    def _log(self, msg, done=None, total=None, stage=None):
        if self.progress_callback:
            self.progress_callback(msg, done, total, stage)
        else:
            print(msg)

    def scan_entities(self):
        self._log("도면 파일 불러오는 중...")
        
        # 1. IGES 314 & DE 색상 테이블 고속 로드
        de_colors = extract_iges_colors(self.iges_path)
        
        status = self.reader.ReadFile(self.iges_path)
        if status != IFSelect_RetDone:
            raise Exception("IGES 파일 읽기 실패")
            
        self.model = self.reader.IGESModel()
        nb_entities = self.model.NbEntities()
        
        # 명백한 비판넬 시스템 객체 제외 패턴
        exclude_pattern = re.compile(r'^(10153|12900|13905|13911|19348|STAMP_PUNCH|Split|Shell(?!\())')

        # 2. 이름 가진 엔티티 인덱스 수집
        named_indices = []
        for i in range(1, nb_entities + 1):
            ent = self.model.Entity(i)
            if ent.HasName():
                # 일부 IGES 엔티티는 HasName()이 True여도 NameValue()가 None일 수 있다.
                # 이런 엔티티는 이름 없는 것으로 취급해 전체 처리가 중단되지 않게 한다.
                try:
                    name_value = ent.NameValue()
                    name = name_value.ToCString().strip() if name_value is not None else ''
                except Exception:
                    name = ''
                if not name or name in ('$', ','):
                    continue
                named_indices.append((i, name, ent))

        # 3. 순차적 서브 엔티티 스캔으로 판넬별 고유 색상 매핑 (0.05초 내 완료)
        if de_colors:
            for idx, (ent_idx, name, ent) in enumerate(named_indices):
                next_idx = named_indices[idx + 1][0] if idx + 1 < len(named_indices) else nb_entities + 1
                part_color = None
                for sub_i in range(ent_idx, min(next_idx, ent_idx + 1000)):
                    de_idx = 2 * sub_i - 1
                    if de_idx in de_colors:
                        part_color = de_colors[de_idx]
                        break
                if part_color:
                    self.panel_colors[name] = part_color
                    c_name = clean(name)
                    if c_name:
                        self.panel_colors[c_name] = part_color
            self._log(f"도면 색상 정보 {len(self.panel_colors)}개 인식 완료.")

        # 4. 용접점 및 판넬 엔티티 분류 (기존 로직 100% 동일 보존)
        for i, name, ent in named_indices:
            weld_info = extract_weld_info(name)
            if weld_info is not None:
                overlap_count, point_number = weld_info
                
                # 다중 세그먼트(상단, 하단, 측면 등)를 모두 entities 리스트에 수집
                if name not in self.weld_entities:
                    self.weld_entities[name] = {
                        'entities': [],
                        'records': [],
                        'overlap': overlap_count,
                        'weld_no': point_number
                    }
                self.weld_entities[name]['entities'].append(ent)
                # model entity index를 함께 보존해야 동일 weld name이 여러 IGES
                # branch에 복제된 경우 branch별 좌표를 따로 계산할 수 있다.
                self.weld_entities[name]['records'].append({
                    'entity': ent,
                    'model_index': i,
                })
            else:
                cleaned = clean(name)
                if cleaned and not exclude_pattern.match(name):
                    # 메타데이터(품번, 재질, 두께) 수집
                    info = parse(name)
                    if info:
                        pno = info['part_no']
                        if pno not in self.panel_info_map:
                            self.panel_info_map[pno] = info
                    
                    if name not in self.panel_entities:
                        self.panel_entities[name] = []
                    # 동일한 이름이 vertex/edge/group 등 여러 IGES entity에
                    # 붙어 있을 수 있으므로 model index와 entity type까지 보존한다.
                    # load_model()에서 Type402 group의 실제 surface member를
                    # 직접 조립할 때 이 정보가 필요하다.
                    try:
                        ent_type = int(ent.TypeNumber())
                    except Exception:
                        ent_type = None
                    self.panel_entities[name].append({
                        'entity': ent,
                        'model_index': i,
                        'type': ent_type,
                    })
                            
        self._log(f"용접점 {len(self.weld_entities)}개, 판넬 엔티티 그룹 {len(self.panel_entities)}개, 고유 품번 메타데이터 {len(self.panel_info_map)}개 탐지됨.")

        # IGES Type 402 Group 구조를 일반적으로 해석한다. 특정 품번/차종명은
        # 사용하지 않고, 실제 추출된 판넬 품번과 그룹 참조 그래프만 이용한다.
        try:
            self.structure_metadata = build_structure_metadata(
                self.iges_path, model=self.model, known_panel_parts=self.panel_info_map.keys())
            st = self.structure_metadata.get('stats', {})
            self._log(f"IGES 그룹 구조 분석: ASSY 맵 {st.get('assy_keys', 0)}개, "
                      f"용접조합 힌트 {st.get('weld_combo_hints', 0)}개")
        except Exception as e:
            # 구조 정보가 없는 IGES도 기존 거리기반으로 계속 처리한다.
            self.structure_metadata = {}
            self._log(f"IGES 그룹 구조 분석 생략(거리기반 계속): {e}")


    def transfer_entity(self, ent):
        self.reader.ClearShapes()
        if not self.reader.TransferEntity(ent):
            return None
        return self.reader.Shape(self.reader.NbShapes())

    def _transfer_entity_all_shapes(self, ent):
        """한 IGES entity가 만든 모든 OCC shape를 하나의 shape로 반환한다.

        Type402 Group/Associativity를 ``TransferEntity``하면 OCCT가 멤버별로
        여러 Shape를 생성할 수 있다. 기존 ``transfer_entity``는 마지막 Shape만
        반환하므로 조립 위치가 적용된 실제 panel instance의 일부가 유실될 수 있다.

        그룹 전용 경로에서는 ``OneShape()``를 우선 사용하고, 지원되지 않거나
        실패하면 모든 ``Shape(i)``를 Compound로 묶는다. 일반 weld point 변환은
        기존 ``transfer_entity``를 그대로 사용해 회귀 범위를 최소화한다.
        """
        try:
            self.reader.ClearShapes()
            if not self.reader.TransferEntity(ent):
                return None
        except Exception:
            return None

        # pythonocc/OCCT 버전에 따라 OneShape()가 제공된다. 이는 TransferEntity로
        # 생성된 모든 결과 shape를 하나로 합친 결과라 group placement 보존에 유리하다.
        try:
            if hasattr(self.reader, 'OneShape'):
                one = self.reader.OneShape()
                if one is not None and not one.IsNull():
                    return one
        except Exception:
            pass

        try:
            n = int(self.reader.NbShapes())
        except Exception:
            n = 0
        if n <= 0:
            return None
        if n == 1:
            try:
                shp = self.reader.Shape(1)
                return shp if shp is not None and not shp.IsNull() else None
            except Exception:
                return None

        compound = TopoDS_Compound()
        builder = BRep_Builder()
        builder.MakeCompound(compound)
        added = 0
        for i in range(1, n + 1):
            try:
                shp = self.reader.Shape(i)
                if shp is None or shp.IsNull():
                    continue
                builder.Add(compound, shp)
                added += 1
            except Exception:
                continue
        return compound if added else None

    @staticmethod
    def _shape_extents(shape):
        """shape의 bbox 크기(dx,dy,dz)를 반환. 위치는 비교하지 않는다."""
        if shape is None or shape.IsNull():
            return None
        try:
            box = Bnd_Box()
            brepbndlib.Add(shape, box)
            if box.IsVoid():
                return None
            xmin, ymin, zmin, xmax, ymax, zmax = box.Get()
            return (max(0.0, xmax-xmin), max(0.0, ymax-ymin), max(0.0, zmax-zmin))
        except Exception:
            return None

    def _transfer_group_instance_shape(self, group_de):
        """named Type402 panel group을 '실제 instance 위치'로 변환한다.

        v8.1까지는 group 아래 Type144 leaf를 개별 TransferEntity하여 compound로
        재조립했다. 일부 CATIA IGES에서는 조립/instance placement가 group transfer
        단계에서 적용되고 leaf 직접 transfer에는 동일하게 반영되지 않아, 특정 ASSY
        family가 weld point에서 수백 mm 떨어진 것처럼 보일 수 있다.

        따라서 v8.2에서는 panel의 named Type402 group 자체를 모든 결과 shape와 함께
        우선 transfer한다. 다만 group transfer가 보조 topology를 과도하게 포함하는
        IGES도 있으므로 leaf-compound와 bbox '크기'를 비교해 크기가 현저히 다른 경우
        기존 leaf 방식으로 보수적으로 fallback한다. 위치 차이는 의도된 instance
        placement일 수 있으므로 비교 기준에서 제외한다.
        """
        try:
            de = int(group_de)
            ent = self.model.Entity((de + 1) // 2)
        except Exception:
            return None, 'none'

        direct = self._transfer_entity_all_shapes(ent)
        leaf = self._transfer_group_surface_compound(de)

        if direct is None or direct.IsNull():
            return (leaf, 'leaf') if leaf is not None and not leaf.IsNull() else (None, 'none')
        if leaf is None or leaf.IsNull():
            return direct, 'group'

        dext = self._shape_extents(direct)
        lext = self._shape_extents(leaf)
        if dext and lext:
            # 각 축 크기가 모두 비슷하면 group transfer를 신뢰한다. 매우 얇은 판넬의
            # 한 축 때문에 비율이 폭주하지 않도록 절대 오차 2mm를 허용한다.
            comparable = True
            for a, b in zip(dext, lext):
                hi = max(a, b)
                lo = min(a, b)
                if hi <= 2.0:
                    continue
                if lo <= 1.0e-9 or hi > max(lo * 4.0, lo + 20.0):
                    comparable = False
                    break
            if not comparable:
                return leaf, 'leaf_guard'

        return direct, 'group'

    def _transfer_group_surface_compound(self, group_de):
        """Type402 group의 실제 trimmed-surface member만 Compound로 조립한다.

        named Type402 group 자체를 TransferEntity()하면 IGES/OCCT 빌드에 따라
        그룹의 보조 topology 또는 중첩 참조까지 합성 Shape에 섞일 수 있다.
        그러면 서로 멀리 있는 sibling panel이 동일한 최근접면을 공유하는 것처럼
        보이는 false hit가 발생할 수 있다.

        여기서는 특정 품번/타점/폴더명을 전혀 보지 않고 raw IGES 참조 그래프에서
        Type144(Trimmed Parametric Surface) leaf만 재귀적으로 모아 판넬 Shape를
        구성한다. 메타데이터가 없거나 surface member를 만들지 못하면 None을
        반환해 기존 TransferEntity(group) 경로로 안전하게 fallback한다.
        """
        if not self.structure_metadata or group_de is None:
            return None
        group_members = self.structure_metadata.get('group_members', {}) or {}
        de_types = self.structure_metadata.get('de_types', {}) or {}

        try:
            root = int(group_de)
        except Exception:
            return None

        surface_des = []
        seen = set()
        stack = [root]
        while stack:
            de = stack.pop()
            if de in seen:
                continue
            seen.add(de)
            members = group_members.get(str(de), []) or []
            for m in members:
                try:
                    m = int(m)
                except Exception:
                    continue
                typ = de_types.get(str(m))
                try:
                    typ = int(typ) if typ is not None else None
                except Exception:
                    typ = None
                if typ == 144:
                    surface_des.append(m)
                elif typ == 402:
                    stack.append(m)

        if not surface_des:
            return None

        compound = TopoDS_Compound()
        builder = BRep_Builder()
        builder.MakeCompound(compound)
        added = 0
        for de in surface_des:
            # IGES directory entry 번호는 1,3,5... 순서이고 model entity index는
            # (DE+1)//2와 대응한다. 같은 가정은 iges_structure._name_map_from_model
            # 에서도 이미 사용 중이다.
            model_index = (de + 1) // 2
            try:
                ent = self.model.Entity(model_index)
                shp = self.transfer_entity(ent)
            except Exception:
                shp = None
            if shp is None or shp.IsNull():
                continue
            try:
                builder.Add(compound, shp)
                added += 1
            except Exception:
                continue

        return compound if added else None

    @staticmethod
    def _norm_group_label(name):
        """IGES 구조 그룹명을 비교용으로만 정규화한다."""
        return re.sub(r'[^A-Z0-9]+', '', str(name or '').upper())

    def _final_shape_roots(self):
        """도면의 '#Final Shape' Type402 그룹 DE 목록을 반환한다.

        특정 차종/품번/타점은 사용하지 않는다. '#Final Shape'라는 IGES 구조
        루트가 실제로 존재하는 도면에서만 필터를 활성화한다.
        """
        graph = (self.structure_metadata.get('group_graph', {})
                 if self.structure_metadata else {}) or {}
        roots = set()
        for de, rec in graph.items():
            if self._norm_group_label(rec.get('name')) == 'FINALSHAPE':
                try:
                    roots.add(int(de))
                except Exception:
                    pass
        return roots

    def _is_de_under_final_shape(self, de, final_roots=None):
        """주어진 IGES DE가 '#Final Shape' 자신 또는 그 descendant인지 판별."""
        if not self.structure_metadata or de is None:
            return False
        if final_roots is None:
            final_roots = self._final_shape_roots()
        if not final_roots:
            return False
        try:
            start = int(de)
        except Exception:
            return False
        if start in final_roots:
            return True

        parent_map = self.structure_metadata.get('de_parent_groups', {}) or {}
        graph = self.structure_metadata.get('group_graph', {}) or {}
        stack = [start]
        seen = set()
        while stack:
            cur = stack.pop()
            if cur in seen:
                continue
            seen.add(cur)
            parents = parent_map.get(str(cur))
            if parents is None:
                parents = (graph.get(str(cur), {}) or {}).get('parents', [])
            for par in parents or []:
                try:
                    par = int(par)
                except Exception:
                    continue
                if par in final_roots:
                    return True
                if par not in seen:
                    stack.append(par)
        return False

    def get_weld_point(self, entities):
        """
        용접점 엔티티들의 형상으로부터 정확한 3D 중심점(gp_Pnt)을 추출합니다.
        """
        for ent in reversed(entities):
            shp = self.transfer_entity(ent)
            if shp is not None and not shp.IsNull():
                if shp.ShapeType() == TopAbs_VERTEX:
                    try:
                        return BRep_Tool.Pnt(topods.Vertex(shp))
                    except Exception:
                        pass
                try:
                    b = Bnd_Box()
                    brepbndlib.Add(shp, b)
                    if not b.IsVoid():
                        xn, yn, zn, xx, yx, zx = b.Get()
                        return gp_Pnt((xn + xx) / 2.0, (yn + yx) / 2.0, (zn + zx) / 2.0)
                except Exception:
                    pass
        return None

    def load_model(self):
        self._log("판넬 지오메트리 변환 및 공간 트리 생성 중...")
        count = 0
        total = len(self.panel_entities)
        final_roots = self._final_shape_roots()
        if final_roots:
            self._log(f"#Final Shape 하위 geometry만 판넬 후보로 사용 ({len(final_roots)} root)")

        for p_name, ents in self.panel_entities.items():
            count += 1
            if count % 20 == 0:
                self._log(f"판넬 모양 분석 중... ({count}/{total})",
                          done=count, total=total, stage='extract_mesh')

            # '#Final Shape'가 존재하는 IGES에서는 그 하위 descendant에 속한
            # entity만 거리 계산 후보로 사용한다. INPUT_CARRYOVER_PART_REF /
            # #External Geometry 등에 존재하는 복제 판넬이 같은 품번의 최소거리
            # 후보를 가로채는 문제를 일반적으로 차단한다. '#Final Shape' 자체가
            # 없는 다른 형식의 IGES는 기존 전체 후보 동작으로 안전하게 fallback한다.
            candidate_ents = ents
            if final_roots:
                idx_to_de = self.structure_metadata.get('model_index_to_de', {}) or {}
                filtered = []
                for rec in ents:
                    try:
                        de = idx_to_de.get(str(rec.get('model_index')))
                        if de is None:
                            de = 2 * int(rec.get('model_index')) - 1
                    except Exception:
                        de = None
                    if self._is_de_under_final_shape(de, final_roots):
                        filtered.append(rec)
                if not filtered:
                    continue
                candidate_ents = filtered

            p_shp = None
            # v8.2: 같은 판넬명이 #Final Shape 안의 여러 Type402 instance에 반복될 수 있다.
            # 이전에는 candidate_ents의 마지막 group 하나만 골랐기 때문에 실제 용접점
            # 근처 instance가 아닌 다른 branch의 형상을 대표 shape로 잡아 수백 mm 거리로
            # 보이거나, 유효거리 내 후보가 통째로 사라질 수 있었다.
            #
            # 이제 동일 판넬명의 *모든 #Final Shape 하위 Type402 group*에서 Type144
            # surface를 조립해 하나의 compound로 합친다. 그러면 BRepExtrema가 그중 실제
            # 용접점에 가장 가까운 instance를 자연스럽게 선택한다. External Geometry 등은
            # 위 final_roots 필터에서 이미 제외되므로 과거 duplicate 문제는 재도입하지 않는다.
            group_recs = [r for r in candidate_ents if r.get('type') == 402]
            if group_recs:
                idx_to_de = self.structure_metadata.get('model_index_to_de', {}) if self.structure_metadata else {}
                merged = TopoDS_Compound()
                merged_builder = BRep_Builder()
                merged_builder.MakeCompound(merged)
                added_groups = 0
                seen_group_de = set()
                for group_rec in group_recs:
                    group_de = idx_to_de.get(str(group_rec.get('model_index')))
                    if group_de is None:
                        try:
                            group_de = 2 * int(group_rec.get('model_index')) - 1
                        except Exception:
                            group_de = None
                    try:
                        group_de_i = int(group_de) if group_de is not None else None
                    except Exception:
                        group_de_i = None
                    if group_de_i is None or group_de_i in seen_group_de:
                        continue
                    seen_group_de.add(group_de_i)
                    # v8.2: named panel Type402 group 자체를 우선 transfer하여
                    # CATIA/IGES instance placement를 보존한다. leaf 재조립은 direct
                    # group shape가 없거나 bbox 크기 검증에 실패할 때만 fallback.
                    shp_i, shape_mode = self._transfer_group_instance_shape(group_de_i)
                    if shp_i is None or shp_i.IsNull():
                        continue
                    try:
                        merged_builder.Add(merged, shp_i)
                        added_groups += 1
                    except Exception:
                        continue
                if added_groups:
                    p_shp = merged

            # 구조 메타데이터가 없거나 Type144 surface 조립에 실패한 일반 IGES는
            # 기존 동작으로 그대로 fallback한다.
            if p_shp is None or p_shp.IsNull():
                p_shp = None
                for rec in reversed(candidate_ents):
                    ent = rec.get('entity') if isinstance(rec, dict) else rec
                    shp = self.transfer_entity(ent)
                    if shp is not None and not shp.IsNull():
                        p_shp = shp
                        break
                    
            if p_shp is not None and not p_shp.IsNull():
                # 1) 이름 자체에서 파싱 시도
                info = parse(p_name)
                
                # 2) 파싱 실패 시, 품번 맵에서 매핑 (#Final_<품번> 등)
                if not info:
                    cleaned = clean(p_name)
                    for pno, pinfo in self.panel_info_map.items():
                        if pno in cleaned:
                            info = pinfo
                            break
                            
                # 3) 맵에도 없지만 품번 패턴이 있는 경우 panel_info_map 에서 재조회
                if not info:
                    cleaned = clean(p_name)
                    if not re.search(r'\d+mm\b', cleaned, re.IGNORECASE):
                        m_pno = re.search(r'\b([0-9]{5}[\-]?[0-9A-Za-z]{3,6}(?:_(?:in|out))?)\b', cleaned)
                        if m_pno:
                            pno = m_pno.group(1).replace('-', '')
                            info = self.panel_info_map.get(pno)

                # 단품 판넬 조건: 유효한 정보가 있고, 반드시 두께(thickness > 0)가 존재하는 단품만 채택
                # (재질/두께가 없는 상위 어셈블리나 구조 폴더는 자동 제외)
                if not info or float(info.get('thickness', 0.0)) <= 0:
                    continue

                bbox = Bnd_Box()
                brepbndlib.Add(p_shp, bbox)
                if bbox.IsVoid():
                    continue
                xmin, ymin, zmin, xmax, ymax, zmax = bbox.Get()
                bbox_volume = (xmax - xmin) * (ymax - ymin) * (zmax - zmin)
                
                # 껍데기/더미 필터링
                if bbox_volume < 1.0:
                    continue

                # 거리 계산 고속화를 위한 메쉬화
                BRepMesh_IncrementalMesh(p_shp, 0.05)

                # 원본 색상 탐색 (1. 이름 매핑 -> 2. 품번 매핑 -> 3. 기본값)
                panel_color = None
                if p_name in self.panel_colors:
                    panel_color = self.panel_colors[p_name]
                elif clean(p_name) in self.panel_colors:
                    panel_color = self.panel_colors[clean(p_name)]
                elif info and info.get('part_no'):
                    pno = info['part_no']
                    for k, v in self.panel_colors.items():
                        if pno in k:
                            panel_color = v
                            break

                if panel_color is None:
                    panel_color = (0.5, 0.5, 0.5)

                self.panels_data.append({
                    'name': p_name,
                    'shape': p_shp,
                    'bbox': bbox,
                    'bbox_volume': bbox_volume,
                    'info': info,
                    'color': panel_color
                })
        # stage='extract_mesh'를 명시한다 - 안 그러면 self._log()가 stage=None ->
        # progress()가 'extract'로 대체하는데(위 log() 참고), 이미 25%까지 올라간
        # 퍼센트/스테퍼가 이 로그 한 줄 때문에 0%/1단계로 순간 되돌아갔다가
        # 곧바로 다음 단계에서 다시 올라가는 것처럼 보였다(실제로 지적받음).
        self._log(f"판넬 {len(self.panels_data)}개 분석 완료.", stage='extract_mesh')

    @staticmethod
    def _support_type_name(shape_type):
        """BRepExtrema support 종류를 사람이 읽을 수 있는 문자열로 변환한다.

        점-판넬 최소거리가 같더라도 실제 판넬 FACE에 투영된 경우와 판넬
        EDGE/VERTEX 끝단에 걸린 경우는 물리적 의미가 다르다. FACE support가
        실제 접합 판넬을 식별하는 더 강한 geometry 증거이므로 downstream
        tie-break에 보존한다. 특정 품번/타점에는 의존하지 않는다.
        """
        # SupportTypeShape2()는 TopAbs_ShapeEnum이 아니라
        # BRepExtrema_SupportType을 반환한다. 따라서 TopAbs_FACE/EDGE/VERTEX와
        # 비교하면 항상 빗나갈 수 있다. pythonocc-core가 enum 상수를 직접
        # 노출하는 경우에는 그것을 우선 비교한다.
        try:
            if BRepExtrema_IsInFace is not None and shape_type == BRepExtrema_IsInFace:
                return 'face'
            if BRepExtrema_IsOnEdge is not None and shape_type == BRepExtrema_IsOnEdge:
                return 'edge'
            if BRepExtrema_IsVertex is not None and shape_type == BRepExtrema_IsVertex:
                return 'vertex'
        except Exception:
            pass

        # SWIG enum 표현은 OCC/pythonocc 버전에 따라
        # 'BRepExtrema_IsInFace', '<...IsOnEdge: 1>', 숫자형 등으로 다를 수 있다.
        # 이름이 포함되는 표현은 문자열로도 안전하게 인식한다.
        text = str(shape_type if shape_type is not None else '').upper().replace('_', '')
        if 'ISINFACE' in text or 'INFACE' in text or text.endswith('FACE'):
            return 'face'
        if 'ISONEDGE' in text or 'ONEDGE' in text or text.endswith('EDGE'):
            return 'edge'
        if 'ISVERTEX' in text or text.endswith('VERTEX'):
            return 'vertex'
        return 'other'

    @staticmethod
    def _support_rank(name):
        # 면 > 선 > 점. 'other'는 판별 정보가 없는 기존 IGES와 동일 취급.
        return {'face': 3, 'edge': 2, 'vertex': 1}.get(str(name or '').lower(), 0)

    def _point_panel_distance_detail(self, w_vertex, panel_shape):
        """점-판넬 최소거리와 그 최소점이 놓인 topology support를 반환한다.

        BRepExtrema는 같은 최소거리에도 여러 해(solution)를 가질 수 있다.
        거리 허용오차 안의 해 중 FACE support가 있으면 FACE를 대표값으로
        선택한다. 이렇게 하면 판넬 끝단/모서리가 우연히 같은 거리로 잡힌
        sibling보다 실제 판넬 면 위에 놓인 후보가 우선된다.
        """
        dist_calc = BRepExtrema_DistShapeShape()
        dist_calc.LoadS1(w_vertex)
        dist_calc.LoadS2(panel_shape)
        dist_calc.Perform()
        if not dist_calc.IsDone():
            return None
        d = float(dist_calc.Value())

        best_type = 'other'
        best_rank = 0
        solution_count = 0
        try:
            solution_count = int(dist_calc.NbSolution())
        except Exception:
            solution_count = 0

        # OCC 버전에 따라 SupportTypeShape2가 없거나 enum 표현이 다를 수 있으므로
        # 실패하면 distance-only(기존 동작)로 안전하게 fallback한다.
        if solution_count > 0 and hasattr(dist_calc, 'SupportTypeShape2'):
            tol = max(1.0e-7, abs(d) * 1.0e-7)
            for i in range(1, solution_count + 1):
                try:
                    # 모든 solution은 전역 최소거리 해지만 OCC 수치오차를 고려해
                    # PointOnShape2를 강제로 재계산하지 않고 support type만 본다.
                    typ = self._support_type_name(dist_calc.SupportTypeShape2(i))
                    rank = self._support_rank(typ)
                    if rank > best_rank:
                        best_type, best_rank = typ, rank
                except Exception:
                    continue

        # v7: 용접점 -> 판넬 최근접점 방향을 보존한다.
        # 실제 판넬 stack이라면 각 판넬의 최근접점 방향은 같은 적층축에
        # 평행(또는 반평행)하게 놓이는 경향이 있다. 거리/support/사양/트리가
        # 완전히 동률인 sibling 후보를 품번 하드코딩 없이 가르기 위한
        # 마지막 geometry 증거로 downstream에서 사용한다.
        stack_dx = stack_dy = stack_dz = None
        try:
            if solution_count > 0 and hasattr(dist_calc, 'PointOnShape1') and hasattr(dist_calc, 'PointOnShape2'):
                best_vec = None
                best_vec_rank = -1
                for i in range(1, solution_count + 1):
                    try:
                        typ = self._support_type_name(dist_calc.SupportTypeShape2(i)) \
                            if hasattr(dist_calc, 'SupportTypeShape2') else 'other'
                        rank = self._support_rank(typ)
                        p1 = dist_calc.PointOnShape1(i)
                        p2 = dist_calc.PointOnShape2(i)
                        vx = float(p2.X() - p1.X())
                        vy = float(p2.Y() - p1.Y())
                        vz = float(p2.Z() - p1.Z())
                        norm = (vx * vx + vy * vy + vz * vz) ** 0.5
                        if norm <= 1.0e-12:
                            continue
                        vec = (vx / norm, vy / norm, vz / norm)
                        if rank > best_vec_rank:
                            best_vec_rank = rank
                            best_vec = vec
                    except Exception:
                        continue
                if best_vec is not None:
                    stack_dx, stack_dy, stack_dz = best_vec
        except Exception:
            pass

        return {
            'distance': d,
            'support_type': best_type,
            'support_rank': best_rank,
            'support_solutions': solution_count,
            'stack_dx': stack_dx,
            'stack_dy': stack_dy,
            'stack_dz': stack_dz,
        }

    @staticmethod
    def _weld_assy_family_labels(contexts):
        """용접점 조상 Type402 이름의 ``AAAAA&BBBBB``에서 5자리 ASSY family를 추출.

        추출 단계에는 아직 사용자가 선택한 사양표 variant가 없으므로 여기서는
        geometry 후보를 삭제하지 않고 진단 메타데이터만 남긴다. 실제 사양 variant
        선택은 condition_engine의 spec_filter가 사양표와 structure JSON을 함께 보고 한다.
        """
        for ctx in contexts or ():
            if not isinstance(ctx, dict):
                continue
            for raw in ctx.get('ancestors', ()) or ():
                text = str(raw or '').upper()
                if '&' not in text:
                    continue
                sides = text.split('&')
                found = []
                for side in sides:
                    # 각 & 조각에서 독립적인 5자리 숫자 중심 family token을 찾는다.
                    matches = re.findall(r'(?<![0-9A-Z])([0-9A-Z]{5})(?![0-9A-Z])', side)
                    matches = [m for m in matches if sum(ch.isdigit() for ch in m) >= 4]
                    if len(matches) == 1 and matches[0] not in found:
                        found.append(matches[0])
                if len(found) >= 2:
                    return found
        return []

    def _weld_assy_family_part_pool(self, families):
        """WELD-AAAAA&BBBBB family별로 IGES 구조상 가능한 descendant 단품을 모은다.

        현재 사양 variant는 extraction 단계에서 알 수 없으므로 같은 family의 모든
        variant descendant를 보존한다. downstream spec_filter가 현재 사양의 exact
        variant만 선택한다. 특정 family/suffix 값은 하드코딩하지 않는다.
        """
        variants = (self.structure_metadata.get('assy_variants', {})
                    if self.structure_metadata else {}) or {}
        out = {}
        for family in families or ():
            fam = re.sub(r'[^0-9A-Z]', '', str(family or '').upper())
            if not fam:
                continue
            parts = set()
            for key, records in variants.items():
                nk = re.sub(r'[^0-9A-Z]', '', str(key or '').upper())
                if not nk.startswith(fam):
                    continue
                for rec in records or ():
                    if not isinstance(rec, dict):
                        continue
                    for pn in rec.get('parts', ()) or ():
                        pnorm = re.sub(r'[^0-9A-Z]', '', str(pn or '').upper())
                        if pnorm:
                            parts.add(pnorm)
            if parts:
                out[fam] = parts
        return out


    def process_welds(self):
        # stage='extract_weld' 명시 - 위 load_model() 끝의 같은 이유.
        self._log("용접점 거리 계산 및 판넬 매칭 중 (중심점 기준 고속 연산)...", stage='extract_weld')
        total_welds = len(self.weld_entities)
        
        # 타점번호 기준 정렬
        sorted_welds = sorted(self.weld_entities.items(), key=lambda x: _weld_no_sort_key(x[1]['weld_no']))
        
        for w_idx, (w_name, w_data) in enumerate(sorted_welds, 1):
            if w_idx % 20 == 0 or w_idx == 1 or w_idx == total_welds:
                self._log(f"용접점 분석 중... ({w_idx}/{total_welds}) : {w_name}",
                          done=w_idx, total=total_welds, stage='extract_weld')
                
            # 동일 weld name이 여러 사양/ASSY branch에 복제되어 있을 때
            # 엔티티를 하나로 합쳐 마지막 형상 좌표 하나만 쓰지 않는다.
            # branch context별 엔티티 그룹에서 각각 대표 좌표를 구하고, 각 좌표에
            # 대해 기존 5 mm 기준을 그대로 적용한 뒤 후보를 합친다.
            # branch 메타데이터가 없는 일반 IGES는 기존 방식으로 자동 fallback한다.
            idx_to_de = (self.structure_metadata.get('model_index_to_de', {})
                         if self.structure_metadata else {})
            ctx_list = (self.structure_metadata.get('weld_entity_contexts', {})
                        .get(w_name, [])) if self.structure_metadata else []
            ctx_by_de = {int(c.get('de')): c for c in ctx_list if c.get('de') is not None}

            branch_groups = OrderedDict()
            for rec in w_data.get('records', []):
                de = idx_to_de.get(str(rec.get('model_index')))
                try:
                    de = int(de) if de is not None else None
                except Exception:
                    de = None
                ctx = ctx_by_de.get(de, {})
                branch_des = tuple(ctx.get('branch_group_de') or [])
                branch_parts = tuple(ctx.get('branch_parts') or [])
                # 조상 panel context가 있으면 그것을 branch key로 사용한다.
                # 없으면 같은 weld name의 엔티티들을 기존처럼 한 그룹으로 둔다.
                key = ('branch', branch_des, branch_parts) if (branch_des or branch_parts) else ('fallback',)
                branch_groups.setdefault(key, {'entities': [], 'contexts': []})
                branch_groups[key]['entities'].append(rec['entity'])
                if ctx:
                    branch_groups[key]['contexts'].append(ctx)

            if not branch_groups:
                branch_groups[('fallback',)] = {
                    'entities': list(w_data.get('entities', [])), 'contexts': []}

            weld_points = []
            all_point_contexts = []
            for bg in branch_groups.values():
                pnt = self.get_weld_point(bg['entities'])
                if pnt is not None:
                    contexts_i = bg.get('contexts', [])
                    weld_points.append((pnt, contexts_i))
                    all_point_contexts.extend(contexts_i)
            if not weld_points:
                continue
            weld_assy_families = self._weld_assy_family_labels(all_point_contexts)
            weld_family_part_pool = self._weld_assy_family_part_pool(weld_assy_families)
            weld_family_union = set().union(*weld_family_part_pool.values()) if weld_family_part_pool else set()

            # 여러 branch 좌표에서 발견된 동일 품번은 최소 거리만 유지한다.
            # max_hit_mm 값은 절대 변경하지 않는다.
            hit_by_part = {}
            weld_vertices = []
            for w_pnt, point_contexts in weld_points:
                w_vertex_i = BRepBuilderAPI_MakeVertex(w_pnt).Shape()
                weld_vertices.append(w_vertex_i)
                w_box = Bnd_Box()
                w_box.Update(w_pnt.X(), w_pnt.Y(), w_pnt.Z(),
                             w_pnt.X(), w_pnt.Y(), w_pnt.Z())
                w_box.Enlarge(self.max_hit_mm + 1.0)

                for p in self.panels_data:
                    if p['bbox'].IsOut(w_box):
                        continue
                    detail = self._point_panel_distance_detail(w_vertex_i, p['shape'])
                    if detail is None:
                        continue
                    d = detail['distance']
                    if d > self.max_hit_mm:
                        continue
                    part_no = p['info']['part_no']
                    prev = hit_by_part.get(part_no)
                    # 동일 품번이 여러 branch/형상으로 존재하면 거리 우선.
                    # 거리가 사실상 같을 때만 FACE/EDGE/VERTEX support 품질을
                    # tie-break로 사용한다.
                    replace = prev is None or d < prev[0] - 1.0e-7
                    if (not replace and prev is not None
                            and abs(d - prev[0]) <= 1.0e-7
                            and detail.get('support_rank', 0) > prev[2].get('support_rank', 0)):
                        replace = True
                    if replace:
                        hit_by_part[part_no] = (d, p, detail)

            # WELD-AAAAA&BBBBB 관계가 있는데 일반 5 mm 후보에서 한 ASSY family가
            # 통째로 사라진 경우, 그 family만 별도로 구조 descendant에서 복구한다.
            # 다른 family의 정상 후보는 그대로 유지하며 전체 geometry fallback으로
            # 되돌리지 않는다. 이 단계는 현재 사양을 모르므로 모든 variant descendant
            # 중 실제 3D 거리가 가까운 후보를 보존하고, exact 사양 variant 선택은
            # condition_engine/spec_filter.py가 담당한다. 단, 복구 후보도 반드시
            # self.max_hit_mm 이내여야 하며 거리 gate를 넘는 후보는 추가하지 않는다.
            if weld_family_part_pool and weld_vertices:
                hit_norms = {re.sub(r'[^0-9A-Z]', '', str(k or '').upper())
                             for k in hit_by_part}
                missing_family_parts = {
                    fam: parts for fam, parts in weld_family_part_pool.items()
                    if not (hit_norms & parts)
                }
                if missing_family_parts:
                    panels_by_norm = {}
                    for p in self.panels_data:
                        pn = p['info']['part_no']
                        pnorm = re.sub(r'[^0-9A-Z]', '', str(pn or '').upper())
                        panels_by_norm.setdefault(pnorm, []).append(p)

                    for fam, family_parts in missing_family_parts.items():
                        family_hits = []
                        for pnorm in family_parts:
                            for p in panels_by_norm.get(pnorm, ()):
                                best = None
                                for w_vertex_i in weld_vertices:
                                    detail = self._point_panel_distance_detail(w_vertex_i, p['shape'])
                                    if detail is None:
                                        continue
                                    d = detail['distance']
                                    if (best is None or d < best[0] - 1.0e-7
                                            or (abs(d - best[0]) <= 1.0e-7
                                                and detail.get('support_rank', 0) > best[2].get('support_rank', 0))):
                                        best = (d, p, detail)
                                # v8.0: family 복구도 기존 geometry 허용거리 안에서만 인정한다.
                                # 구조상 같은 ASSY family라는 이유만으로 수십~수백 mm 떨어진
                                # 판넬을 강제로 끌어오지 않는다. 유효거리 내 후보가 없으면
                                # 그 family는 미확정으로 남겨 downstream이 NO_SPEC_MATCH/검토 대상으로
                                # 처리하게 한다. 특정 품번/사양/타점 값은 사용하지 않는다.
                                if best is not None and best[0] <= self.max_hit_mm:
                                    family_hits.append(best)

                        # family 전체 descendant를 CSV에 쏟지 않도록 가까운 후보만
                        # 보존한다. 최소한 여러 variant sibling을 비교할 수 있도록
                        # 예상 겹수보다 여유 있게 유지한다.
                        family_hits.sort(key=lambda h: (h[0], -h[2].get('support_rank', 0), h[1]['bbox_volume']))
                        keep_n = max(int(w_data.get('overlap') or 1) + 4, 6)
                        kept = 0
                        seen_family_parts = set()
                        for d, p, detail in family_hits:
                            part_no = p['info']['part_no']
                            if part_no in seen_family_parts:
                                continue
                            seen_family_parts.add(part_no)
                            prev = hit_by_part.get(part_no)
                            if prev is None or d < prev[0] - 1.0e-7:
                                hit_by_part[part_no] = (d, p, detail)
                            kept += 1
                            if kept >= keep_n:
                                break

            hits = list(hit_by_part.values())
            # 결과 row의 내부 디버그용 weld shape는 첫 branch 좌표를 대표로 둔다.
            w_vertex = weld_vertices[0]
            
            # 거리 오름차순(가장 가까운 순), 거리 같으면 부피 오름차순(단품 우선)
            hits.sort(key=lambda h: (h[0], -h[2].get('support_rank', 0), h[1]['bbox_volume']))
            
            # 중복 품번 제거 (가장 가까운 1개만 보존)
            seen_parts = set()
            unique_hits = []
            for d, p, detail in hits:
                part_no = p['info']['part_no']
                if part_no in seen_parts:
                    continue
                seen_parts.add(part_no)
                unique_hits.append((d, p, detail))
                
            expected_overlap = w_data['overlap']
            weld_no_extracted = w_data['weld_no']

            # Type 402 트리에서 이 용접점의 조상에 `A+B(+C)` 형태의 설계 조합
            # 그룹이 남아 있으면 거리 후보를 검증/보강한다. 특정 품번 패턴을
            # 하드코딩하지 않고 그룹 토큰과 실제 후보 품번을 일반적으로 resolve한다.
            # 동일 용접명이 여러 사양 그룹에 복제된 경우 combo가 여러 개일 수 있어
            # 한 조합으로 잘라내지 않고, 어느 combo에도 속하지 않는 후보만 제거한다.
            combos = (self.structure_metadata.get('weld_to_combos', {})
                      .get(w_name, [])) if self.structure_metadata else []
            candidate_parts = [p['info']['part_no'] for _, p, _ in unique_hits]
            # direct/weld-specific Type402만 구조 증거로 승격한다. 짧은 token이
            # 여러 품번에 매칭되면 임의로 하나를 고르지 않으며, 그 token 하나가
            # 모호하다고 combo 전체를 폐기하지도 않는다. 유일하게 확정된 판넬은
            # partial anchor로 남겨 spec_filter가 나머지 자리를 사양표 + 활성 ASSY
            # descendant + geometry/distance로 보완할 수 있게 한다.
            direct_hints = combo_resolution_hints(combos, candidate_parts)
            complete_direct = [rec['resolved'] for rec in direct_hints
                               if rec['complete'] and len(rec['resolved']) == expected_overlap]
            partial_direct = [rec['resolved'] for rec in direct_hints
                              if rec['resolved'] and not rec['complete']
                              and len(rec['resolved']) < expected_overlap]

            # 중복 anchor 제거. complete와 동일한 partial은 기록하지 않는다.
            structure_combos = []
            for combo in complete_direct + partial_direct:
                if combo and combo not in structure_combos:
                    structure_combos.append(combo)

            # complete direct combo도 geometry 후보 자체는 삭제하지 않는다.
            # direct Type402는 downstream의 강한 구조 증거(structure_combo)로 남기되,
            # 현재 사양에서 exact physical part가 다른 sibling variant일 수 있으므로
            # 사양별 resolver가 교차검증할 후보군은 보존해야 한다.
            # partial combo와 마찬가지로 여기서 unique_hits를 slicing하지 않는다.

            # global_weld_combos는 도면 전체에서 모인 약한 힌트다. 사양 branch가
            # 다른 동일 위치 타점에 적용될 수 있으므로 CSV의 structure_combo에도
            # 싣지 않는다. 이렇게 해야 downstream이 global 조합을 direct 구조 증거로
            # 오인하여 실제 geometry 후보를 삭제/확정하는 일이 없다.
            structure_combo_text = ' | '.join('+'.join(c) for c in structure_combos)
            structure_parts = {pn for combo in structure_combos for pn in combo}
            
            # 사양표(조건표) 구분을 위해 근처에 접촉/배치된 모든 사양별 판넬 후보를 슬라이싱 없이 전부 포함
            panel_no = 1
            for d, p, detail in unique_hits:
                self.results.append({
                    'weld_no': weld_no_extracted,
                    'weld_name': w_name,
                    'panel_no': panel_no,
                    'part_number': p['info']['part_no'],
                    'material': p['info']['material'],
                    'thickness': p['info']['thickness'],
                    'distance': f"{d:.6f}",
                    'support_type': detail.get('support_type', 'other'),
                    'support_rank': detail.get('support_rank', 0),
                    'support_solutions': detail.get('support_solutions', 0),
                    'stack_dx': '' if detail.get('stack_dx') is None else f"{detail.get('stack_dx'):.9f}",
                    'stack_dy': '' if detail.get('stack_dy') is None else f"{detail.get('stack_dy'):.9f}",
                    'stack_dz': '' if detail.get('stack_dz') is None else f"{detail.get('stack_dz'):.9f}",
                    'overlap_expected': expected_overlap,
                    'weld_point_no': weld_no_extracted,
                    'structure_combo': structure_combo_text,
                    # 현재 사양 variant는 extraction 단계에서 결정하지 않는다.
                    # WELD Type402에 남아 있는 ASSY family만 진단용으로 보존한다.
                    'weld_assy_families': '&'.join(weld_assy_families),
                    'source': 'structure' if complete_direct else 'surface',
                    '_weld_shape': w_vertex, 
                    '_panel_shape': p['shape'],
                })
                panel_no += 1
                
        # stage='extract_weld' 명시 - 위 load_model()/process_welds() 시작부와 같은 이유.
        self._log(f"용접점 매칭 완료 -> 총 {len(self.results)}개 판넬 조합 매칭됨.", stage='extract_weld')
        return self.results

    def run(self):
        self.scan_entities()
        self.load_model()
        return self.process_welds()

