# -*- coding: utf-8 -*-
"""IGES 파일을 3D로 미리 보여주기 위한 STL 내보내기.

iges_parser.py의 본 파이프라인(용접점-판넬조합 매칭, 재질/색상 파싱)과는
완전히 별개다 - 미리보기는 "지금 고른 파일이 맞는 도면인지" 눈으로 훑어보는
용도다.

실제 도면 파일(177MB~910MB, entity 57만 개 이상)로 재보니 IGES 전체를
처음부터 다시 읽는 건(export_iges_preview_stl) 그 자체로 몇 분씩 걸려서
"파일 고르자마자 미리보기" 용도로는 못 쓴다 - 병목이 STL 변환이 아니라
IGESControl_Reader.ReadFile() 자체다. 그래서 기본 경로는
export_shapes_preview_stl() 이다: 추출 파이프라인이 이미 다 읽고
메쉬화까지 끝낸 parser.panels_data의 shape를 그대로 재사용해서 만든다 -
추가로 파일을 읽지 않으므로 사실상 공짜다. 파일을 처음부터 다시 읽는
export_iges_preview_stl()은 나중에(예: 실행 전 즉시 미리보기 버튼을
붙이게 되면) 쓸 수 있게 남겨만 둔다."""
from OCC.Core.IGESControl import IGESControl_Reader
from OCC.Core.IFSelect import IFSelect_RetDone
from OCC.Core.BRepMesh import BRepMesh_IncrementalMesh
from OCC.Core.StlAPI import StlAPI_Writer
from OCC.Core.TopoDS import TopoDS_Compound
from OCC.Core.BRep import BRep_Builder


def export_shapes_preview_stl(shapes, out_stl_path):
    """이미 메쉬화된 TopoDS_Shape 목록을 하나의 STL로 합쳐 쓴다.

    shapes가 비어있으면 아무것도 안 쓰고 False를 돌려준다(판넬을 하나도
    못 찾은 도면 - 캡처 이미지가 없는 경우와 같은 조건)."""
    if not shapes:
        return False

    compound = TopoDS_Compound()
    builder = BRep_Builder()
    builder.MakeCompound(compound)
    for shp in shapes:
        builder.Add(compound, shp)

    writer = StlAPI_Writer()
    writer.SetASCIIMode(False)
    return bool(writer.Write(compound, out_stl_path))


def export_iges_preview_stl(iges_path, out_stl_path, linear_deflection=0.8):
    """iges_path 전체를 처음부터 다시 읽어 out_stl_path에 STL로 쓴다.

    실제 도면 규모(수백 MB)에서는 이 ReadFile 자체가 몇 분씩 걸릴 수 있어
    지금은 안 쓴다(모듈 docstring 참고) - 작은 파일이거나 별도 캐시/백그라운드
    처리가 붙기 전까지는 export_shapes_preview_stl()을 쓴다."""
    reader = IGESControl_Reader()
    status = reader.ReadFile(iges_path)
    if status != IFSelect_RetDone:
        raise ValueError(f'IGES 파일을 읽을 수 없습니다: {iges_path}')
    reader.TransferRoots()
    shape = reader.OneShape()

    BRepMesh_IncrementalMesh(shape, linear_deflection)

    writer = StlAPI_Writer()
    writer.SetASCIIMode(False)
    if not writer.Write(shape, out_stl_path):
        raise ValueError(f'STL로 내보내지 못했습니다: {iges_path}')
