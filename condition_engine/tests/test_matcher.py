"""용접번호 -> 판넬 -> 재질/두께 -> 용접조건 체인 테스트.

실행: python -m unittest condition_engine.tests.test_matcher -v
"""
import csv
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

from columns import resolve_columns, first_data_row  # noqa: E402

from matcher import (build_condition_db, build_condition_db_auto,  # noqa: E402
                     match_condition, split_alt, material_key, read_origin,
                     ORIGIN_REAL, ORIGIN_FAKE, ORIGIN_UNKNOWN)
from part_master import (parse_part_name, resolve_part,           # noqa: E402
                         load_part_master, build_master_from_names)
from weld_point_db import (build_weld_point_index, find_weld_point,   # noqa: E402
                           read_weld_points, find_weld_point_by_series,
                           SERIES_OK, SERIES_NOT_FOUND, SERIES_AMBIGUOUS)
from lookup import (WeldConditionLookup, OK, NO_CONDITION,        # noqa: E402
                    MATERIAL_UNKNOWN, NO_WELD_POINT, SIMILAR, AMBIGUOUS_SERIES)
from matcher import similar_conditions, describe_key             # noqa: E402
from spec_filter import (load_spec, check_combo, find_specs_for_combo,  # noqa: E402
                         filter_geometry_for_spec, choose_panels_for_spec)
from legacy_converter import read_gu, read_sin, write_to_template, convert  # noqa: E402
from generate_report import (write_spec_reports, write_report,               # noqa: E402
                             read_weld_numbers_from_template, FIRST_DATA_ROW)
from weld_point_db import PanelRow                                # noqa: E402
import image_manager                                              # noqa: E402
import server_client                                              # noqa: E402

# 팀 서버(server_config.json이 가리키는 주소)가 실제로 살아있을 수 있다 -
# 2026-09-02에 실제로 겪음: 여기서 mock 없이 테스트를 돌렸다가 이 파일의
# 가짜 사양표 픽스처가 그대로 운영 spec_entries 테이블에 4번 업로드된 사고가
# 있었다(/spec_upload). lookup.py가 서버 응답 유무에 따라 결과가 달라지므로
# (정확일치 없으면 서버가 살아있을 때만 PREDICTED로 빠진다), 테스트가 서버
# 상태에 따라 통과/실패가 갈리는 것 자체도 문제다. 그래서 이 모듈의 모든
# 테스트에서 서버 호출 자체를 완전히 막는다 - "서버 꺼짐"과 동일하게
# predict()는 None, upload_spec()은 False, fetch_all_specs()는 None을
# 돌려주게 해서, 네트워크 상태와 무관하게 항상 같은 결과가 나오게 한다.
_server_patchers = []


def setUpModule():
    patches = {
        'predict': None,
        'upload_spec': False,
        'fetch_all_specs': None,
        'log_result': False,
    }
    for name, retval in patches.items():
        p = mock.patch.object(server_client, name, return_value=retval)
        p.start()
        _server_patchers.append(p)


def tearDownModule():
    for p in _server_patchers:
        p.stop()
    _server_patchers.clear()


MOCK_DIR = os.path.join(os.path.dirname(__file__), '..', '..', 'data', 'mock')
RAW_DIR = os.path.join(os.path.dirname(__file__), '..', '..', 'data', 'raw')
# 템플릿은 mock 사본이 아니라 실제 코드(generate_report.py/legacy_converter.py)가
# 런타임에 쓰는 data/raw/weld_condition_template.xlsx 그대로 검증한다 -
# 두 파일이 갈라지면 테스트는 통과하는데 실제 앱은 깨지는 문제를 막는다.
TEMPLATE_XLSX = os.path.join(RAW_DIR, 'weld_condition_template.xlsx')
# 아진산업이 실제로 주는 구버전 조건표 원본 - build_condition_db_auto()가
# 이걸 자동 변환해서 읽을 수 있는지 실물 파일로 검증한다. data/mock/의
# weld_condition_mock.xlsx(조건사례집 형식)는 우리 코드가 지원하는 두 형식
# (우리 템플릿 / 구버전·신버전) 어디에도 안 맞아 더는 테스트에 안 쓴다.
REAL_CONDITION_XLSX = os.path.join(
    MOCK_DIR, 'LX3 EXTN 판넬조건표_REV.03_240921(구버전).xlsx')


def _clear_row(ws, r, last_col):
    """행 하나를 통째로 비운다.

    템플릿의 첫 데이터 행(5행)에는 예시 값이 미리 채워져 있다 - 안 지우고
    쓰면 우리가 안 건드린 칸(예: 재질②)에 예시값이 그대로 남아 조합 키에
    엉뚱한 판넬이 섞여 들어간다(실제로 겪음).
    """
    for c in range(1, last_col + 1):
        ws.cell(row=r, column=c).value = None


def _make_condition_file(tmpdir, name, rows):
    """검사용 조건 DB 엑셀을 만든다. rows = [(용접번호, 1통전 전류, 가압력, 비고), ...]

    실제 템플릿을 복사해 쓴다. 헤더 없이 값만 찍으면 열을 찾지 못해
    (열 위치를 헤더 이름으로 잡으므로) 데이터가 통째로 무시된다.
    """
    path = os.path.join(tmpdir, name)
    shutil.copy(TEMPLATE_XLSX, path)
    wb = openpyxl.load_workbook(path)
    ws = wb['용접조건표']
    cols = resolve_columns(ws)
    for r, (weld_no, current, force, note) in enumerate(rows, start=first_data_row(ws)):
        _clear_row(ws, r, cols['last_col'])
        ws.cell(row=r, column=cols['lh']).value = weld_no
        ws.cell(row=r, column=cols['materials'][0]).value = 'SPCC'
        ws.cell(row=r, column=cols['thicknesses'][0]).value = 1.0
        ws.cell(row=r, column=cols['pulses'][0][0]).value = current
        ws.cell(row=r, column=cols['pulses'][0][1]).value = 3.0
        ws.cell(row=r, column=cols['force']).value = force
        ws.cell(row=r, column=cols['note']).value = note
    wb.save(path)
    return path


def _make_multi_panel_condition_file(tmpdir, name, rows):
    """_make_condition_file()과 같은데 판넬을 여러 장 채운다.

    rows = [(용접번호, [(재질,두께), ...], 1통전 전류, 가압력, 비고), ...]
    """
    path = os.path.join(tmpdir, name)
    shutil.copy(TEMPLATE_XLSX, path)
    wb = openpyxl.load_workbook(path)
    ws = wb['용접조건표']
    cols = resolve_columns(ws)
    for r, (weld_no, panels, current, force, note) in enumerate(rows, start=first_data_row(ws)):
        _clear_row(ws, r, cols['last_col'])
        ws.cell(row=r, column=cols['lh']).value = weld_no
        for i, (material, thickness) in enumerate(panels):
            ws.cell(row=r, column=cols['materials'][i]).value = material
            ws.cell(row=r, column=cols['thicknesses'][i]).value = thickness
        ws.cell(row=r, column=cols['pulses'][0][0]).value = current
        ws.cell(row=r, column=cols['pulses'][0][1]).value = 3.0
        ws.cell(row=r, column=cols['force']).value = force
        ws.cell(row=r, column=cols['note']).value = note
    wb.save(path)
    return path


def _write_weld_points_csv(path, rows):
    """rows = [(weld_no, weld_name, panel_no, part_number, material, thickness,
    distance[, source]), ...]. source 생략하면 빈 문자열(REL_SURFACE 아님) -
    기존 호출부와 동일하게 동작한다."""
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(['weld_no', 'weld_name', 'panel_no', 'part_number',
                    'material', 'thickness', 'distance', 'source'])
        for row in rows:
            row = tuple(row)
            if len(row) < 8:
                row = row + ('',) * (8 - len(row))
            w.writerow(row)


class TestPartMaster(unittest.TestCase):
    """② 품번 마스터 - 부품명에서 재질·두께 파싱"""

    def test_parse_encoded_name(self):
        info = parse_part_name('65158AA000_SPFC590DP_1.2T')
        self.assertEqual(info.part_no, '65158AA000')
        self.assertEqual(info.material, 'SPFC590DP')
        self.assertEqual(info.thickness, 1.2)
        self.assertEqual(info.source, 'name')

    def test_parse_thickness_variants(self):
        for name, expected in [('A_SPCC_1T', 1.0), ('A_SPCC_1.0T', 1.0),
                               ('A_SPCC_0.65T', 0.65), ('A_SPCC_1.10t', 1.10)]:
            self.assertEqual(parse_part_name(name).thickness, expected, name)

    def test_material_with_slash_and_dash(self):
        """SGACC60/60G-A 처럼 / 와 - 가 섞인 재질명도 파싱돼야 함."""
        info = parse_part_name('65152AA000_SGACC60/60G-A_0.65T')
        self.assertEqual(info.material, 'SGACC60/60G-A')
        self.assertEqual(info.thickness, 0.65)

    def test_unencoded_names_are_unknown(self):
        """하드웨어 품번이나 재질 정보 없는 품번은 추정하지 않고 unknown 처리."""
        for name in ['65151AA000', '10217-10000_LH', '']:
            info = parse_part_name(name)
            self.assertFalse(info.is_resolved, name)
            self.assertEqual(info.source, 'unknown', name)

    def test_master_fills_gap(self):
        master = {'65151AA000': ('SPFC590G-A', 0.7)}
        info = resolve_part('65151AA000', master)
        self.assertTrue(info.is_resolved)
        self.assertEqual(info.source, 'master')
        self.assertEqual(info.thickness, 0.7)

    def test_master_not_used_when_name_parses(self):
        """부품명에서 풀리면 마스터보다 부품명이 우선."""
        master = {'65158AA000': ('WRONG', 9.9)}
        info = resolve_part('65158AA000_SPFC590DP_1.2T', master)
        self.assertEqual(info.source, 'name')
        self.assertEqual(info.material, 'SPFC590DP')

    def test_build_master_from_names(self):
        master = build_master_from_names(['65158AA000_SPFC590DP_1.2T', '65151AA000'])
        self.assertIn('65158AA000', master)
        self.assertNotIn('65151AA000', master)


class TestWeldPointDB(unittest.TestCase):
    """① 용접점 DB - CATIA 추출 CSV(판넬 1장 = 1행) 읽기

    data/mock/weld_points.csv에 기대는 대신(공유 mock 파일이라 실제 데이터로
    계속 교체됨 - TestLookupChain과 같은 이유) 자체 합성 CSV를 쓴다.
    """

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        csv_path = os.path.join(cls.tmpdir, 'weld_points.csv')
        _write_weld_points_csv(csv_path, [
            # panel_no를 일부러 뒤섞어 써서 정렬이 실제로 되는지 확인
            ('0001', 'WT_TEST_0001', 2, 'PN-B', 'SGACC', 0.8, 0),
            ('0001', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('9002', 'WT_TEST_9002', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('9002', 'WT_TEST_9002', 2, 'PN-B', 'SGACC', 0.8, 5.0),
        ])
        cls.index = build_weld_point_index(csv_path)
        cls.points = read_weld_points(csv_path)

    def test_index_not_empty(self):
        self.assertGreater(len(self.index), 0)

    def test_rows_are_grouped_into_weld_points(self):
        """같은 weld_name의 여러 행이 용접점 하나로 묶여야 함."""
        point = find_weld_point('WT_TEST_0001', self.index)
        self.assertIsNotNone(point)
        self.assertGreaterEqual(len(point.panels), 2, '용접점은 판넬 2장 이상을 접합함')
        self.assertEqual([p.panel_no for p in point.panels],
                         sorted(p.panel_no for p in point.panels), 'panel_no 순으로 정렬돼야 함')

    def test_material_and_thickness_come_from_csv(self):
        """추출 CSV가 재질·두께를 이미 채워서 준다."""
        point = find_weld_point('WT_TEST_0001', self.index)
        for panel in point.panels:
            self.assertTrue(panel.material)
            self.assertIsNotNone(panel.thickness)

    def test_lookup_by_weld_name_and_by_seq(self):
        """도면 용접번호로도, 타점 순번으로도 찾을 수 있어야 함."""
        by_name = find_weld_point('WT_TEST_0001', self.index)
        by_seq = find_weld_point(by_name.weld_no, self.index)
        self.assertEqual(by_name.weld_name, by_seq.weld_name)

    def test_far_panel_is_flagged(self):
        """Shell 최소거리가 크면 접합 대상인지 의심 표시."""
        point = find_weld_point('WT_TEST_9002', self.index)
        self.assertTrue(point.has_far_panel)
        self.assertTrue(any(p.distance and p.distance > 1.0 for p in point.panels))

    def test_normal_points_are_not_flagged(self):
        point = find_weld_point('WT_TEST_0001', self.index)
        self.assertFalse(point.has_far_panel)

    def test_missing_weld_no_returns_none(self):
        self.assertIsNone(find_weld_point('존재하지_않는_번호', self.index))


class TestConditionDB(unittest.TestCase):
    """③ 조건 DB - 재질+두께 조합 -> 용접조건

    setUpClass는 아진산업이 실제로 주는 구버전 조건표 원본을 그대로
    build_condition_db_auto()에 넣어서 검증한다 - "실제 양식대로 온
    조건표를 아무거나 던져줘도 읽혀야 한다"는 요구사항 그대로.
    """

    @classmethod
    def setUpClass(cls):
        cls.db, cls.conflicts = build_condition_db_auto(REAL_CONDITION_XLSX)

    def test_db_not_empty(self):
        self.assertGreater(len(self.db), 0)

    def test_conflicts_are_real_and_reported(self):
        """실물 데이터라 같은 재질조합에 조건이 다른 행이 실제로 존재한다 -
        지어내지 않고 conflicts로 그대로 보고돼야 한다(0건이어야 하는 게
        아니라, 감지 자체가 되는지가 중요)."""
        self.assertIsInstance(self.conflicts, list)
        self.assertGreater(len(self.conflicts), 0, '실물 조건표엔 보통 충돌이 있다')

    def test_panel_order_is_ignored(self):
        """판넬을 어떤 순서로 넣든 같은 조건이 나와야 함."""
        key = next(iter(self.db))
        panels = list(key)
        self.assertEqual(match_condition(panels, self.db),
                         match_condition(list(reversed(panels)), self.db))

    def test_unknown_combo_returns_none(self):
        self.assertIsNone(match_condition([('존재하지않는재질', 9.9)], self.db))

    def test_alt_is_excluded_from_key(self):
        """ALT가 달라도 주재질·두께가 같으면 같은 조합으로 봐야 함."""
        self.assertEqual(split_alt('SPFC590 G-A (ALT SPFC591)'), ('SPFC590 G-A', 'SPFC591'))
        self.assertEqual(split_alt('SPCC'), ('SPCC', None))
        self.assertEqual(material_key('SPFC590 G-A (ALT SPFC591)'),
                         material_key('SPFC590G-A(ALT SPFC590)'))

    def test_material_key_ignores_spacing_and_case(self):
        """조건표는 사람이 입력하므로 표기 흔들림을 흡수해야 함."""
        self.assertEqual(material_key('SGACC60/60 G-A'), material_key('sgacc60/60g-a'))

    def test_origin_tag_is_read(self):
        self.assertEqual(read_origin('[실측] 어쩌고'), ORIGIN_REAL)
        self.assertEqual(read_origin('[가상] 어쩌고'), ORIGIN_FAKE)
        self.assertEqual(read_origin('태그 없음'), ORIGIN_UNKNOWN)
        self.assertEqual(read_origin(None), ORIGIN_UNKNOWN)

    def test_db_has_real_origin(self):
        """legacy_converter가 변환한 행은 전부 [실측] 태그가 붙는다 - 과거
        조건표를 옮긴 것이지 임의로 지어낸 값이 아니므로."""
        origins = {c.origin for c in self.db.values()}
        self.assertEqual(origins, {ORIGIN_REAL})

    def test_real_data_wins_over_fake(self):
        """같은 조합이 실측·가상 양쪽에 있으면 실측(승인조건)이 이겨야 함."""
        with tempfile.TemporaryDirectory() as tmp:
            # 가상 행을 먼저, 실측 행을 뒤에 둬도 실측이 이겨야 한다
            path = _make_condition_file(tmp, 'mixed.xlsx', [
                ('V001', 9.9, 220, '[가상] 임의'),
                ('0001', 6.0, 220, '[실측] 승인'),
            ])
            db, conflicts = build_condition_db(path)
            cond = match_condition([('SPCC', 1.0)], db)
            self.assertEqual(cond.origin, ORIGIN_REAL)
            self.assertTrue(cond.is_approved)
            self.assertEqual(cond.pulses[0][0], 6.0)
            self.assertEqual(conflicts, [], '출처가 다른 건 충돌이 아니라 우선순위로 처리')

    def test_fake_does_not_overwrite_real_regardless_of_order(self):
        """실측이 먼저 오고 가상이 뒤에 와도 실측이 유지돼야 함."""
        with tempfile.TemporaryDirectory() as tmp:
            path = _make_condition_file(tmp, 'mixed2.xlsx', [
                ('0001', 6.0, 220, '[실측] 승인'),
                ('V001', 9.9, 220, '[가상] 임의'),
            ])
            db, _ = build_condition_db(path)
            self.assertEqual(match_condition([('SPCC', 1.0)], db).origin, ORIGIN_REAL)

    def test_conflict_detection_fires_on_bad_data(self):
        """같은 조합에 다른 조건을 일부러 넣으면 conflicts로 잡혀야 함."""
        with tempfile.TemporaryDirectory() as tmp:
            path = _make_condition_file(tmp, 'bad.xlsx', [
                ('0001', 6.0, 220, '[실측] 승인'),
                ('0002', 7.0, 300, '[실측] 승인'),
            ])
            _, conflicts = build_condition_db(path)
            self.assertEqual(len(conflicts), 1)
            self.assertEqual(conflicts[0][1:], ('0001', '0002'))

    def test_same_tier_duplicate_becomes_median_and_flags_review(self):
        """등급이 같은(둘 다 실측 또는 둘 다 가상) 중복은 항목별 중앙값으로
        확정되고 '검토 필요'로 표시돼야 한다 (팀 결정 - 여러 승인조건 중
        하나를 임의로 골라 쓰는 대신 중앙값을 대푯값으로 쓰고, 그 사실을
        needs_review로 그대로 드러낸다)."""
        with tempfile.TemporaryDirectory() as tmp:
            path = _make_condition_file(tmp, 'dup.xlsx', [
                ('0001', 7.0, 220, '[실측] 승인'),
                ('0002', 8.0, 220, '[실측] 승인'),
                ('0003', 9.0, 220, '[실측] 승인'),
                ('0004', 6.0, 220, '[실측] 승인'),
            ])
            db, conflicts = build_condition_db(path)
            cond = match_condition([('SPCC', 1.0)], db)
            self.assertEqual(cond.pulses[0][0], 7.5, '전류는 6/7/8/9의 중앙값(7.5)이어야 함')
            self.assertTrue(cond.needs_review, '값이 여러 개라 대푯값으로 메운 경우이므로 검토 필요로 표시돼야 함')
            self.assertEqual(set(cond.variant_sources), {'0001', '0002', '0003', '0004'})
            self.assertEqual(len(conflicts), 3, '나머지 3건은 동급 중복으로 잡혀야 함')


class TestLookupChain(unittest.TestCase):
    """용접번호 하나로 전 단계를 관통하는지 (요구사항의 메인 기능)

    data/mock/의 weld_points.csv·part_master.csv에 기대는 대신, 이 테스트
    안에서 스스로 일관된 작은 데이터셋을 만든다 - 공유 mock 파일은 실제
    데이터로 계속 교체되고 있어서(이번 세션에서만 세 번), 거기 기대는
    테스트는 그때마다 같이 깨진다.
    """

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()

        weld_points_csv = os.path.join(cls.tmpdir, 'weld_points.csv')
        _write_weld_points_csv(weld_points_csv, [
            # 정상 조합 (조건 DB에 있음) - 판넬 2장
            ('0001', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('0001', 'WT_TEST_0001', 2, 'PN-B', 'SGACC', 0.8, 0),
            # 조건 DB에 없는 조합
            ('9001', 'WT_TEST_9001', 1, 'PN-C', 'SPFC590', 1.2, 0),
            ('9001', 'WT_TEST_9001', 2, 'PN-D', 'SGACC', 0.7, 0),
            # 정상 조합인데 판넬 하나가 거리 초과(far)
            ('9002', 'WT_TEST_9002', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('9002', 'WT_TEST_9002', 2, 'PN-B', 'SGACC', 0.8, 5.0),
            # 재질 파싱도 안 되고 마스터에도 없는 품번(하드웨어류)
            ('9901', 'WT_TEST_9901', 1, '10217-10000_LH', '', '', 0),
            # 재질이 비어 있지만 품번 마스터로 보완되는 경우
            ('9902', 'WT_TEST_9902', 1, 'PN-MASTER', '', '', 0),
            ('9902', 'WT_TEST_9902', 2, 'PN-B', 'SGACC', 0.8, 0),
        ])

        part_master_csv = os.path.join(cls.tmpdir, 'part_master.csv')
        with open(part_master_csv, 'w', encoding='utf-8-sig', newline='') as f:
            f.write('part_no,material,thickness\nPN-MASTER,SPCC,1.0\n')

        condition_xlsx = _make_multi_panel_condition_file(cls.tmpdir, 'conditions.xlsx', [
            ('0001', [('SPCC', 1.0), ('SGACC', 0.8)], 6.0, 220, '[실측] 승인'),
        ])

        cls.lookup = WeldConditionLookup(weld_points_csv, part_master_csv, condition_xlsx)

    def test_weld_no_alone_yields_full_result(self):
        """용접번호만 넣으면 판넬조합·재질·두께·용접조건이 전부 채워져야 함."""
        result = self.lookup.lookup('WT_TEST_0001')
        self.assertEqual(result.status, OK)
        self.assertGreaterEqual(result.panel_count, 2)
        self.assertTrue(all(p.is_resolved for p in result.panels))
        self.assertIsNotNone(result.condition)
        self.assertGreater(len(result.condition.pulses), 0)
        self.assertIsNotNone(result.condition.force)

    def test_subtotal_matches_panel_thicknesses(self):
        result = self.lookup.lookup('WT_TEST_0001')
        self.assertAlmostEqual(result.subtotal,
                               round(sum(p.thickness for p in result.panels), 2))

    def test_material_comes_from_csv_by_default(self):
        """추출 CSV가 재질·두께를 주므로 평소에는 파싱/마스터를 거치지 않는다."""
        result = self.lookup.lookup('WT_TEST_0001')
        self.assertEqual({p.source for p in result.panels}, {'csv'})

    def test_blank_material_falls_back_to_master(self):
        """CSV에 재질이 비어 와도 품번 마스터로 보완돼 조건까지 나와야 함."""
        result = self.lookup.lookup('WT_TEST_9902')
        self.assertTrue(any(p.source == 'master' for p in result.panels))
        self.assertEqual(result.status, OK)
        self.assertTrue(all(p.is_resolved for p in result.panels))

    def test_far_panel_is_surfaced_in_result(self):
        """Shell 최소거리가 큰 판넬은 조건이 나오더라도 확인 대상으로 표시돼야 함."""
        result = self.lookup.lookup('WT_TEST_9002')
        self.assertTrue(result.far_panels, 'distance가 큰 판넬이 표시돼야 함')

    def test_novel_combo_is_flagged_not_guessed(self):
        """조건 DB에 없는 조합은 조건을 지어내지 말고 검토 필요로 남겨야 함."""
        result = self.lookup.lookup('WT_TEST_9001')
        self.assertEqual(result.status, NO_CONDITION)
        self.assertIsNone(result.condition)
        self.assertTrue(all(p.is_resolved for p in result.panels), '판넬 정보까지는 나와야 함')

    def test_unresolvable_material_is_flagged(self):
        result = self.lookup.lookup('WT_TEST_9901')
        self.assertEqual(result.status, MATERIAL_UNKNOWN)
        self.assertIsNone(result.condition)

    def test_unknown_weld_no(self):
        result = self.lookup.lookup('WT_TEST_없는번호')
        self.assertEqual(result.status, NO_WELD_POINT)
        self.assertEqual(result.panel_count, 0)

    def test_every_weld_point_resolves_or_is_flagged(self):
        """전 용접점을 훑어도 예외 없이 네 가지 status 중 하나로 분류돼야 함."""
        valid = {OK, NO_CONDITION, MATERIAL_UNKNOWN, NO_WELD_POINT}
        for weld_no in self.lookup.weld_points:
            self.assertIn(self.lookup.lookup(weld_no).status, valid, weld_no)


class TestSimilarConditions(unittest.TestCase):
    """유사조건 추천 (2단계).

    정확일치가 없을 때만 관여하고, 켜려면 similar_threshold를 명시해야
    한다 - 기본은 꺼진 채로 NO_CONDITION 하나만 나와야 한다(하위 호환).
    TestLookupChain과 마찬가지로 스스로 일관된 작은 데이터셋을 만든다.
    """

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        cls.condition_xlsx = _make_multi_panel_condition_file(
            cls.tmpdir, 'conditions.xlsx', [
                ('0001', [('SPCC', 1.0), ('SGACC', 0.8)], 6.0, 220, '[실측] 승인'),
            ])
        cls.db, _ = build_condition_db(cls.condition_xlsx)

        cls.weld_points_csv = os.path.join(cls.tmpdir, 'weld_points.csv')
        _write_weld_points_csv(cls.weld_points_csv, [
            ('9001', 'WT_TEST_9001', 1, 'PN-C', 'SPFC590', 1.2, 0),
            ('9001', 'WT_TEST_9001', 2, 'PN-D', 'SGACC', 0.7, 0),
        ])

    def test_similar_returns_ranked_candidates(self):
        """정확히 없는 조합이어도 가장 가까운 후보가 거리순으로 나와야 함."""
        key = next(iter(self.db))
        near_panels = [(key[0][0], key[0][1] + 0.05)]  # 두께만 살짝 다르게
        candidates = similar_conditions(near_panels, self.db, k=3)
        self.assertGreater(len(candidates), 0)
        dists = [c[0] for c in candidates]
        self.assertEqual(dists, sorted(dists), '거리 오름차순이어야 함')

    def test_similar_confidence_in_range(self):
        key = next(iter(self.db))
        candidates = similar_conditions(list(key), self.db, k=1)
        conf = candidates[0][1]
        self.assertGreaterEqual(conf, 0.0)
        self.assertLessEqual(conf, 1.0)

    def test_describe_key_is_readable(self):
        key = next(iter(self.db))
        text = describe_key(key)
        self.assertIn('+', text) if len(key) > 1 else self.assertTrue(text)

    def test_default_lookup_never_returns_similar(self):
        """similar_threshold를 안 주면 기존 그대로 NO_CONDITION만 나와야 함(하위 호환)."""
        lookup = WeldConditionLookup(self.weld_points_csv, None, self.condition_xlsx)
        result = lookup.lookup('WT_TEST_9001')
        self.assertEqual(result.status, NO_CONDITION)
        self.assertEqual(result.candidates, ())

    def test_low_threshold_upgrades_to_similar(self):
        """임계값을 낮게 주면, 정확일치 없는 조합이 SIMILAR로 분류될 수 있어야 함."""
        lookup = WeldConditionLookup(self.weld_points_csv, None, self.condition_xlsx,
                                     similar_threshold=0.0)
        result = lookup.lookup('WT_TEST_9001')
        self.assertIn(result.status, (NO_CONDITION, SIMILAR))
        if result.status == SIMILAR:
            self.assertGreater(len(result.candidates), 0)
            self.assertIsNone(result.condition, '유사조건은 확정 조건이 아니다')

    def test_impossible_threshold_never_triggers(self):
        """임계값을 1을 넘게 주면 사실상 절대 SIMILAR가 안 나와야 함."""
        lookup = WeldConditionLookup(self.weld_points_csv, None, self.condition_xlsx,
                                     similar_threshold=1.01)
        result = lookup.lookup('WT_TEST_9001')
        self.assertEqual(result.status, NO_CONDITION)


class TestSpecFilter(unittest.TestCase):
    """사양(ASSY)별 부품 구성 필터."""

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        path = os.path.join(cls.tmpdir, 'specification.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        # 1행: 사양(ASSY), 1열: 부품, 값: 수량
        ws.cell(1, 2).value = 'SPEC-A'
        ws.cell(1, 3).value = 'SPEC-B'
        ws.cell(2, 1).value = 'PART-X'
        ws.cell(2, 2).value = 1
        ws.cell(2, 3).value = 0
        ws.cell(3, 1).value = 'PART-Y'
        ws.cell(3, 2).value = 2
        ws.cell(3, 3).value = 1
        wb.save(path)
        cls.specs = load_spec(path)

    def test_load_spec_shape(self):
        self.assertEqual(set(self.specs.keys()), {'SPEC-A', 'SPEC-B'})
        self.assertEqual(self.specs['SPEC-A']['PART-X'], 1)
        self.assertEqual(self.specs['SPEC-A']['PART-Y'], 2)

    def test_combo_succeeds_when_parts_present(self):
        ok, reason = check_combo(['PART-X', 'PART-Y'], 'SPEC-A', self.specs)
        self.assertTrue(ok)
        self.assertEqual(reason, '')

    def test_combo_fails_when_part_not_in_spec(self):
        """PART-X는 SPEC-B에 수량 0 - 그 사양에서는 성립 불가."""
        ok, reason = check_combo(['PART-X'], 'SPEC-B', self.specs)
        self.assertFalse(ok)
        self.assertIn('사양 미포함', reason)

    def test_combo_fails_when_quantity_insufficient(self):
        """PART-Y가 조합에 2번 나오는데 SPEC-B는 1개만 보유."""
        ok, reason = check_combo(['PART-Y', 'PART-Y'], 'SPEC-B', self.specs)
        self.assertFalse(ok)
        self.assertIn('수량 부족', reason)

    def test_unknown_part_is_benefit_of_doubt(self):
        """표에 아예 없는 부품은 판단 보류(통과) - 없다고 단정하지 않는다."""
        ok, reason = check_combo(['PART-UNKNOWN'], 'SPEC-A', self.specs)
        self.assertTrue(ok)

    def test_find_specs_for_combo(self):
        self.assertEqual(find_specs_for_combo(['PART-X', 'PART-Y'], self.specs), ['SPEC-A'])
        self.assertEqual(set(find_specs_for_combo(['PART-Y'], self.specs)), {'SPEC-A', 'SPEC-B'})


class TestLegacyConverter(unittest.TestCase):
    """과거(구버전) 조건표 -> 표준 양식 변환기.

    변환 결과는 우리 템플릿(columns.py 호환)으로 저장돼야 build_condition_db()로
    바로 읽힌다.
    """

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        cls.src = os.path.join(cls.tmpdir, '구버전_판넬조건표.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(1, 1).value = '결합 판넬'   # 구버전 판별용 헤더 키워드
        # 부품목록: No(1) / 품번(2) / (3, 미사용) / 재질(4) / 두께(5)
        ws.cell(5, 1).value = 1
        ws.cell(5, 2).value = 'PN-A'
        ws.cell(5, 4).value = 'SPCC'
        ws.cell(5, 5).value = 1.0
        ws.cell(6, 1).value = 2
        ws.cell(6, 2).value = 'PN-B'
        ws.cell(6, 4).value = 'SGACC'
        ws.cell(6, 5).value = 0.8
        # 타점목록: 타점NO(11) / 결합판넬No(17~20) / 가압력(23) / 통전(25~26, 28~29)
        ws.cell(5, 11).value = 1
        ws.cell(5, 17).value = 1
        ws.cell(5, 18).value = 2
        ws.cell(5, 23).value = 200
        ws.cell(5, 25).value = 50   # 1통전 시간(26쪽이 전류)
        ws.cell(5, 26).value = 6.0  # 1통전 전류
        wb.save(cls.src)

    def test_read_gu_parses_combo_and_condition(self):
        wb = openpyxl.load_workbook(self.src)
        rows = read_gu(wb.active)
        self.assertEqual(len(rows), 1)
        row = rows[0]
        self.assertEqual(row['타점'], '1')
        self.assertEqual({p[0] for p in row['panels']}, {'PN-A', 'PN-B'})
        self.assertEqual(row['pulses'][0], (6.0, 50.0))
        self.assertEqual(row['가압력'], 200.0)

    def test_convert_round_trips_through_our_db_builder(self):
        """변환 결과를 build_condition_db()가 그대로 읽을 수 있어야 한다.

        read_gu()는 원본 값(50ms)을 그대로 돌려주지만(위 test_read_gu_...
        참고), convert()는 read_legacy()를 거치면서 _normalize_row()가
        시간을 CY로 통일한다(legacy_converter.MS_THRESHOLD 이상이면
        ÷MS_PER_CYCLE) - 50ms -> 3.0CY. 예전엔 이 환산이 없어서 기대값이
        50.0이었는데, 환산 로직이 들어온 뒤 실제 동작(3.0)과 안 맞게
        됐던 걸 바로잡는다(2026-09-02, KDK에서 원래도 났던 실패였음)."""
        out = os.path.join(self.tmpdir, '변환결과.xlsx')
        n = convert(self.src, out)
        self.assertEqual(n, 1)
        db, conflicts = build_condition_db(out)
        self.assertEqual(conflicts, [])
        cond = match_condition([('SPCC', 1.0), ('SGACC', 0.8)], db)
        self.assertIsNotNone(cond, '변환된 조합이 그대로 조회돼야 함')
        self.assertEqual(cond.pulses[0], (6.0, 3.0))
        self.assertEqual(cond.force, 200.0)
        self.assertTrue(cond.is_approved, '변환기가 [실측] 태그를 다는지 확인')


class TestReadSinWithOffsetSummaryBlock(unittest.TestCase):
    """신버전(read_sin) - 아진산업 CN8_QTR 실물 조건표 구조를 재현한 회귀 테스트.

    실물 파일을 열어보니 왼쪽에 조합 요약 블록(NO/조합/재료T×4/재료T 합계,
    7칸)이 더 붙어 있어서 열 번호가 통째로 밀려 있었고, 두께 헤더도
    '판두께'가 아니라 '재료t'였다. 옛 read_sin()은 열 번호를 박아뒀었어서
    '타점'을 엉뚱한(요약 블록의) 칸에서 읽는 버그가 있었다 - 헤더 이름
    기반(resolve_columns)으로 바꿔서 고쳤고, 그 회귀를 여기서 고정한다.
    """

    @classmethod
    def setUpClass(cls):
        wb = openpyxl.Workbook()
        ws = wb.active
        # 왼쪽 요약 블록 (col 1~7) - 실물처럼 첫 행에만 값이 있고 나머지는 비어있다
        ws.cell(3, 1).value = 'NO'
        ws.cell(3, 2).value = '조합'
        ws.cell(1, 9).value = '조립 PNL 이미지'
        ws.cell(9, 1).value = 1   # 요약 블록의 'NO' 값 - 타점 칸으로 오독되면 안 된다

        ws.cell(2, 10).value = '타점\n순서'
        ws.cell(4, 11).value = 'LH'
        ws.cell(4, 12).value = 'RH'
        ws.cell(3, 13).value = 'PNL①'
        ws.cell(3, 15).value = 'PNL②'
        ws.cell(3, 21).value = '재질①'
        ws.cell(3, 22).value = '재질②'
        ws.cell(3, 25).value = '재료t①'   # 판두께 대신 별칭
        ws.cell(3, 26).value = '재료t②'
        ws.cell(4, 30).value = '전류'
        ws.cell(4, 31).value = '시간(CY)'
        ws.cell(3, 39).value = '가압력'

        r = 5   # first_data_row() == max(HEADER_ROWS)+1 == 5
        ws.cell(r, 10).value = 7          # 타점순서 - 이게 실제로 읽혀야 할 값
        ws.cell(r, 11).value = 1
        ws.cell(r, 13).value = 'PN-X'
        ws.cell(r, 15).value = 'PN-Y'
        ws.cell(r, 21).value = 'SPFC590'
        ws.cell(r, 22).value = 'SPRC340'
        ws.cell(r, 25).value = 0.7
        ws.cell(r, 26).value = 0.7
        ws.cell(r, 30).value = 6.0
        ws.cell(r, 31).value = 3.0
        ws.cell(r, 39).value = 220
        cls.ws = ws

    def test_seq_read_from_named_column_not_summary_block(self):
        rows = read_sin(self.ws)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['타점'], '7', '요약 블록의 NO(1)이 아니라 타점순서(7)를 읽어야 함')

    def test_thickness_alias_and_panels_parsed(self):
        rows = read_sin(self.ws)
        self.assertEqual(rows[0]['panels'], [('PN-X', 'SPFC590', 0.7), ('PN-Y', 'SPRC340', 0.7)])

    def test_pulses_and_force_parsed(self):
        rows = read_sin(self.ws)
        self.assertEqual(rows[0]['pulses'][0], (6.0, 3.0))
        self.assertEqual(rows[0]['가압력'], 220.0)


class TestColumnAliases(unittest.TestCase):
    """columns.py - 실물 조건표마다 다른 헤더 별칭(판두께/재료t, 판넬조합/조합) 지원."""

    def test_thickness_alias_재료t(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(3, 5).value = '재료t①'
        cols = resolve_columns(ws)
        self.assertEqual(cols['thicknesses'], [5])

    def test_thickness_prefers_판두께_when_both_present_is_not_required(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(3, 5).value = '판두께①'
        cols = resolve_columns(ws)
        self.assertEqual(cols['thicknesses'], [5])

    def test_combo_alias_조합(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(3, 2).value = '조합'
        cols = resolve_columns(ws)
        self.assertEqual(cols['combo'], 2)


class TestHeaderShift(unittest.TestCase):
    """columns.py - 헤더가 통째로 밀린 표에서도 위치를 찾아야 함.

    사용자가 준 실제 예시 파일("99000AJIN000 용접조건표 - 0000.xlsx")의
    3번째 시트가 이랬다 - 헤더가 2~4행이 아니라 6~8행, 표가 오른쪽으로도
    밀려있었음."""

    def test_shifted_header_is_found(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(6, 3).value = '공정'
        ws.cell(6, 4).value = '타점\n순서'
        ws.cell(6, 5).value = '계열'
        ws.cell(7, 5).value = 'LH'
        ws.cell(7, 6).value = 'RH'
        cols = resolve_columns(ws)
        self.assertEqual(cols['seq'], 4)
        self.assertEqual(cols['lh'], 5)
        self.assertEqual(cols['rh'], 6)
        self.assertEqual(cols['last_header_row'], 7)

    def test_first_data_row_follows_shifted_header(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(6, 3).value = '공정'
        ws.cell(7, 5).value = 'LH'
        self.assertEqual(first_data_row(ws), 8)

    def test_stray_data_text_is_not_mistaken_for_header(self):
        """데이터 칸에 우연히 텍스트가 있어도(재질명 등) 헤더 범위로 안 잡혀야 함."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(2, 3).value = '공정'
        ws.cell(3, 5).value = 'LH'
        ws.cell(20, 9).value = 'SPCC그냥재질명텍스트'
        self.assertEqual(first_data_row(ws), 4)

    def test_normal_template_still_returns_5(self):
        """기존 고정 헤더(2~4행) 표는 그대로 5행이 첫 데이터 행이어야 함(회귀 방지)."""
        wb = openpyxl.load_workbook(TEMPLATE_XLSX)
        ws = wb['용접조건표']
        self.assertEqual(first_data_row(ws), 5)


class TestSeriesMatching(unittest.TestCase):
    """weld_point_db.find_weld_point_by_series - "계열" 칸 숫자 표기가
    제각각(0001/001/01/1)이어도 같은 용접점을 찾아야 함.

    내부 순번(weld_no)과 도면 용접번호(weld_name) 뒷자리를 일부러 다르게
    둔다 - 실제 조건표는 내부 순번이 아니라 도면 번호 뒷자리만 적으므로,
    이 둘이 우연히 같은 값이면 기존 정확매칭(find_weld_point)이 먼저
    걸려서 새 폴백 경로를 제대로 검증하지 못한다."""

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        csv_path = os.path.join(cls.tmpdir, 'weld_points.csv')
        _write_weld_points_csv(csv_path, [
            ('1', 'W720_TEST_SP6_SF2_0077', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('2', 'W720_TEST_SP6_SF2_0078', 1, 'PN-B', 'SGACC', 0.8, 0),
            # 뒷자리가 같은 다른 용접점 - 모호함 재현용
            ('3', 'W720_OTHER_SP6_SF3_0078', 1, 'PN-C', 'SPCC', 1.2, 0),
        ])
        cls.points = read_weld_points(csv_path)

    def test_various_digit_formats_match_same_point(self):
        for text in ('0077', '077', '77', 77, 77.0):
            with self.subTest(text=text):
                point, status = find_weld_point_by_series(text, self.points)
                self.assertEqual(status, SERIES_OK)
                self.assertEqual(point.weld_name, 'W720_TEST_SP6_SF2_0077')

    def test_not_found(self):
        point, status = find_weld_point_by_series('9999', self.points)
        self.assertIsNone(point)
        self.assertEqual(status, SERIES_NOT_FOUND)

    def test_ambiguous_when_multiple_share_suffix(self):
        point, status = find_weld_point_by_series('0078', self.points)
        self.assertIsNone(point)
        self.assertEqual(status, SERIES_AMBIGUOUS)

    def test_blank_input_is_not_found(self):
        point, status = find_weld_point_by_series('', self.points)
        self.assertIsNone(point)
        self.assertEqual(status, SERIES_NOT_FOUND)


class TestSeriesLookupFallback(unittest.TestCase):
    """lookup.WeldConditionLookup.lookup() - 정확매칭 실패 시 계열 뒷자리로
    한 번 더 찾는 폴백이 실제로 동작하는지 (요구사항의 새 입력 방식)."""

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        weld_points_csv = os.path.join(cls.tmpdir, 'weld_points.csv')
        _write_weld_points_csv(weld_points_csv, [
            ('1', 'W720_TEST_SP6_SF2_0077', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('1', 'W720_TEST_SP6_SF2_0077', 2, 'PN-B', 'SGACC', 0.8, 0),
            ('2', 'W720_OTHER_SP6_SF3_0078', 1, 'PN-C', 'SPCC', 1.2, 0),
            ('3', 'W720_DUP_SP6_SF4_0078', 1, 'PN-D', 'SPCC', 1.2, 0),
        ])
        condition_xlsx = _make_multi_panel_condition_file(cls.tmpdir, 'conditions.xlsx', [
            ('0077', [('SPCC', 1.0), ('SGACC', 0.8)], 6.0, 220, '[실측] 승인'),
        ])
        cls.lookup = WeldConditionLookup(weld_points_csv, None, condition_xlsx)

    def test_series_digit_variants_resolve_to_same_weld(self):
        for text in ('0077', '77', 77):
            with self.subTest(text=text):
                result = self.lookup.lookup(text)
                self.assertEqual(result.status, OK, text)
                self.assertEqual(result.weld_point.weld_name, 'W720_TEST_SP6_SF2_0077')
                self.assertEqual(result.series, '0077')

    def test_exact_match_still_takes_priority(self):
        """전체 도면 번호나 내부 순번으로 넣으면 기존처럼 정확매칭이 먼저 먹혀야 함."""
        result = self.lookup.lookup('W720_TEST_SP6_SF2_0077')
        self.assertEqual(result.status, OK)

    def test_ambiguous_series_is_flagged(self):
        result = self.lookup.lookup('0078')
        self.assertEqual(result.status, AMBIGUOUS_SERIES)

    def test_unknown_series_is_no_weld_point(self):
        result = self.lookup.lookup('9999')
        self.assertEqual(result.status, NO_WELD_POINT)


class TestMultiFileConditionDB(unittest.TestCase):
    """matcher.build_condition_db_auto - "과거 용접조건표" 여러 파일을
    한 DB로 합칠 때도 기존 우선순위 규칙(실측 승인조건 우선, 동급이면
    먼저 온 파일이 이김)이 파일 경계에도 그대로 적용돼야 함."""

    def test_approved_in_later_file_wins_over_unapproved_in_first(self):
        with tempfile.TemporaryDirectory() as tmp:
            file_a = _make_condition_file(tmp, 'a.xlsx', [('0001', 9.9, 220, '[가상] 임의')])
            file_b = _make_condition_file(tmp, 'b.xlsx', [('0002', 6.0, 220, '[실측] 승인')])
            db, conflicts = build_condition_db_auto([file_a, file_b])
            cond = match_condition([('SPCC', 1.0)], db)
            self.assertEqual(cond.origin, ORIGIN_REAL)
            self.assertEqual(cond.pulses[0][0], 6.0)
            self.assertEqual(conflicts, [])

    def test_same_tier_uses_median(self):
        """같은 등급인데 조건이 다르면 항목별 중앙값으로 확정한다.

        예전엔 "먼저 온 파일이 이긴다"였는데, 승인조건이 여러 개일 때
        하나를 임의로 고르면 나머지를 버리는 셈이라 중앙값으로 바뀌었다
        (요구사항: "같은 조합 여러 조건 있을 시 - 중앙값").
        어느 한 조건을 그대로 쓴 게 아니므로 needs_review 로 표시된다.
        """
        with tempfile.TemporaryDirectory() as tmp:
            file_a = _make_condition_file(tmp, 'a.xlsx', [('0001', 7.0, 220, '[실측] 승인')])
            file_b = _make_condition_file(tmp, 'b.xlsx', [('0002', 8.0, 220, '[실측] 승인')])
            db, conflicts = build_condition_db_auto([file_a, file_b])
            cond = match_condition([('SPCC', 1.0)], db)
            self.assertEqual(cond.pulses[0][0], 7.5, '7.0 과 8.0 의 중앙값')
            self.assertTrue(cond.needs_review, '중앙값으로 메웠으면 검토 필요')
            self.assertEqual(set(cond.variant_sources), {'0001', '0002'})
            self.assertEqual(len(conflicts), 1)

    def test_single_path_string_still_works(self):
        """리스트가 아니라 문자열 하나만 줘도 기존처럼 동작해야 함(하위 호환)."""
        with tempfile.TemporaryDirectory() as tmp:
            file_a = _make_condition_file(tmp, 'a.xlsx', [('0001', 6.0, 220, '[실측] 승인')])
            db_str, _ = build_condition_db_auto(file_a)
            db_list, _ = build_condition_db_auto([file_a])
            self.assertEqual(set(db_str.keys()), set(db_list.keys()))


class TestReadWeldNumbersFromTemplateSeries(unittest.TestCase):
    """generate_report.read_weld_numbers_from_template - 계열(LH/RH) 칸만
    채운 실제 사용 패턴 + 여러 시트 + 헤더가 밀린 시트를 합쳐서 검증."""

    def _make_template(self, tmpdir):
        path = os.path.join(tmpdir, 'series_template.xlsx')
        wb = openpyxl.Workbook()

        ws1 = wb.active
        ws1.title = 'SPEC_A'
        ws1.cell(2, 3).value = '공정'
        ws1.cell(2, 4).value = '계열'
        ws1.cell(3, 4).value = 'LH'
        ws1.cell(3, 5).value = 'RH'
        ws1.cell(5, 4).value = '0001'   # LH
        ws1.cell(6, 5).value = 2        # RH, 표기는 정수 (0001과는 다른 용접점)

        # 헤더가 밀린 시트 - 3번째 시트 재현
        ws2 = wb.create_sheet('SPEC_B')
        ws2.cell(6, 5).value = '계열'
        ws2.cell(7, 5).value = 'LH'
        ws2.cell(7, 6).value = 'RH'
        ws2.cell(9, 6).value = '0021'   # RH

        wb.save(path)
        return path

    def test_reads_lh_rh_across_sheets_with_shift(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = self._make_template(tmp)
            weld_numbers, weld_sides, weld_numbers_by_sheet = read_weld_numbers_from_template(path)
            self.assertEqual(set(weld_numbers), {'0001', '2', '0021'})
            self.assertEqual(weld_sides['0001'], 'LH')
            self.assertEqual(weld_sides['2'], 'RH')
            self.assertEqual(weld_sides['0021'], 'RH')

    def test_numbers_grouped_by_sheet(self):
        """시트별 구분 - 사양별로 시트가 나뉜 템플릿이면 어느 시트에서
        왔는지 알 수 있어야 write_spec_reports가 사양별로 걸러 쓸 수 있다."""
        with tempfile.TemporaryDirectory() as tmp:
            path = self._make_template(tmp)
            _, _, weld_numbers_by_sheet = read_weld_numbers_from_template(path)
            self.assertEqual(weld_numbers_by_sheet['SPEC_A'], ['0001', '2'])
            self.assertEqual(weld_numbers_by_sheet['SPEC_B'], ['0021'])

    def test_same_weld_written_differently_across_sheets_is_not_duplicated(self):
        """같은 용접점을 시트마다 다른 자릿수로 적어 왔어도(실제로 겪음 -
        시트1 "0001", 시트2 "1") 전체 목록(write_report용)엔 한 번만 남아야
        한다. 사양별 목록(write_spec_reports용)은 각 시트 표기 그대로 유지."""
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'dup_series.xlsx')
            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = 'SPEC_A'
            ws1.cell(2, 4).value = '계열'
            ws1.cell(3, 4).value = 'LH'
            ws1.cell(5, 4).value = '0001'
            ws2 = wb.create_sheet('SPEC_B')
            ws2.cell(2, 4).value = '계열'
            ws2.cell(3, 4).value = 'LH'
            ws2.cell(5, 4).value = 1   # SPEC_A의 '0001'과 같은 용접점, 표기만 다름
            wb.save(path)

            weld_numbers, _, weld_numbers_by_sheet = read_weld_numbers_from_template(path)
            self.assertEqual(len(weld_numbers), 1, '정규화하면 같은 용접점이라 전체 목록엔 한 번만')
            self.assertEqual(weld_numbers_by_sheet['SPEC_A'], ['0001'])
            self.assertEqual(weld_numbers_by_sheet['SPEC_B'], ['1'],
                             '사양별 목록은 시트 표기를 그대로 유지해야 함')

    def test_no_recognizable_sheet_raises(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'blank.xlsx')
            openpyxl.Workbook().save(path)
            with self.assertRaises(Exception):
                read_weld_numbers_from_template(path)


class TestSpecSheets(unittest.TestCase):
    """사양(ASSY)별 시트 생성.

    REL_SURFACE는 그대로 정답으로 쓰고, 거리/좌표 기반 조합만 사양표
    수량으로 후보를 걸러낸다. 같은 자리에 사양별로 중복 배치된 판넬을
    실제로 갈라내는 게 핵심이라, 그 시나리오를 직접 재현해서 확인한다.
    """

    @classmethod
    def setUpClass(cls):
        cls.specs = {
            'SPEC_A': {'PART-A': 1, 'PART-B': 1, 'PART-C1': 1, 'PART-C2': 0, 'PART-D': 1},
            'SPEC_B': {'PART-A': 1, 'PART-B': 1, 'PART-C1': 0, 'PART-C2': 1, 'PART-D': 1},
        }

    def _panel(self, part_number, source=''):
        return PanelRow(panel_no=1, part_number=part_number, material='SPCC',
                        thickness=1.0, distance=0.0, source=source)

    def test_filter_geometry_caps_by_spec_quantity(self):
        panels = [self._panel('PART-C1'), self._panel('PART-C2'), self._panel('PART-D')]
        selected = filter_geometry_for_spec(panels, self.specs['SPEC_A'])
        self.assertEqual([p.part_number for p in selected], ['PART-C1', 'PART-D'],
                         'SPEC_A는 PART-C2 수량이 0이라 빠지고 순서는 유지돼야 함')

    def test_choose_panels_rel_surface_is_authoritative(self):
        """REL_SURFACE 조합은 사양표로 걸러내지 않고 그대로 쓴다."""
        panels = [self._panel('PART-A', 'rel_surface'), self._panel('PART-B', 'rel_surface')]
        selected, method = choose_panels_for_spec(panels, 'SPEC_A', self.specs)
        self.assertEqual(method, 'REL_SURFACE')
        self.assertEqual([p.part_number for p in selected], ['PART-A', 'PART-B'])

    def test_choose_panels_rel_surface_rejected_when_spec_disagrees(self):
        """REL_SURFACE 조합이 그 사양표엔 없는 부품을 쓰면 그 시트에서는 빠져야 함."""
        panels = [self._panel('PART-C2', 'rel_surface')]   # SPEC_A엔 PART-C2 수량 0
        selected, method = choose_panels_for_spec(panels, 'SPEC_A', self.specs)
        self.assertEqual(selected, [])
        self.assertEqual(method, 'REL_SURFACE_NOT_APPLICABLE')

    def test_choose_panels_disambiguates_geometry_duplicates_by_spec(self):
        """핵심 시나리오: 같은 위치에 사양별로 중복 배치된 판넬을 사양표로 가른다."""
        panels = [self._panel('PART-C1', 'surface'), self._panel('PART-C2', 'surface'),
                  self._panel('PART-D', 'surface')]
        sel_a, _ = choose_panels_for_spec(panels, 'SPEC_A', self.specs)
        sel_b, _ = choose_panels_for_spec(panels, 'SPEC_B', self.specs)
        self.assertEqual([p.part_number for p in sel_a], ['PART-C1', 'PART-D'])
        self.assertEqual([p.part_number for p in sel_b], ['PART-C2', 'PART-D'])


def _make_spec_sheets_fixture(tmpdir):
    """write_spec_reports() 종단 테스트용 최소 데이터 세트를 만든다.
    반환: (weld_points_csv, spec_xlsx, condition_xlsx)."""
    weld_csv = os.path.join(tmpdir, 'weld_panel_result.csv')
    rows = [
        ('1', 'W720_TEST_0001', '1', 'PART-A', 'SPCC', '1.0', '', 'rel_surface'),
        ('1', 'W720_TEST_0001', '2', 'PART-B', 'SGACC', '0.8', '', 'rel_surface'),
        ('2', 'W720_TEST_0002', '1', 'PART-C1', 'SPCC', '1.0', '0.005', 'surface'),
        ('2', 'W720_TEST_0002', '2', 'PART-C2', 'SPCC', '1.0', '0.006', 'surface'),
        ('2', 'W720_TEST_0002', '3', 'PART-D', 'SGACC', '0.8', '0.003', 'surface'),
    ]
    import csv
    with open(weld_csv, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(['weld_no', 'weld_name', 'panel_no', 'part_number', 'material',
                    'thickness', 'distance', 'source'])
        w.writerows(rows)

    spec_xlsx = os.path.join(tmpdir, 'specification.xlsx')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.cell(1, 2).value = 'SPEC-A'
    ws.cell(1, 3).value = 'SPEC-B'
    for i, (part, qa, qb) in enumerate([
        ('PART-A', 1, 1), ('PART-B', 1, 1), ('PART-C1', 1, 0),
        ('PART-C2', 0, 1), ('PART-D', 1, 1),
    ], start=2):
        ws.cell(i, 1).value = part
        ws.cell(i, 2).value = qa
        ws.cell(i, 3).value = qb
    wb.save(spec_xlsx)

    cond_xlsx = os.path.join(tmpdir, 'cond.xlsx')
    shutil.copy(TEMPLATE_XLSX, cond_xlsx)
    cwb = openpyxl.load_workbook(cond_xlsx)
    cws = cwb['용접조건표']
    ccols = resolve_columns(cws)
    r = first_data_row(cws)
    cws.cell(r, ccols['lh']).value = str(r)
    cws.cell(r, ccols['materials'][0]).value = 'SPCC'
    cws.cell(r, ccols['thicknesses'][0]).value = 1.0
    cws.cell(r, ccols['materials'][1]).value = 'SGACC'
    cws.cell(r, ccols['thicknesses'][1]).value = 0.8
    cws.cell(r, ccols['pulses'][0][0]).value = 7.0
    cws.cell(r, ccols['pulses'][0][1]).value = 10.0
    cws.cell(r, ccols['force']).value = 220
    cws.cell(r, ccols['note']).value = '[실측] 테스트'
    cwb.save(cond_xlsx)

    return weld_csv, spec_xlsx, cond_xlsx


class TestWriteSpecReports(unittest.TestCase):
    """write_spec_reports() 종단 테스트 - 시트가 사양별로 실제로 갈리는지."""

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        weld_csv, spec_xlsx, cond_xlsx = _make_spec_sheets_fixture(cls.tmpdir)
        cls.lookup = WeldConditionLookup(
            weld_csv, os.path.join(cls.tmpdir, 'no_master.csv'), cond_xlsx, spec_xlsx=spec_xlsx)
        cls.out = os.path.join(cls.tmpdir, 'result.xlsx')
        cls.summary = write_spec_reports(cls.out, cls.lookup)

    def test_one_sheet_per_spec(self):
        wb = openpyxl.load_workbook(self.out)
        # write_spec_reports()가 사양 시트 말고도 진단용 "사양 필터 로그" 시트를
        # 항상 하나 더 만든다 - 사양별 시트 집합만 따로 뽑아서 비교한다.
        self.assertEqual(set(wb.sheetnames) - {'사양 필터 로그'}, {'SPEC-A', 'SPEC-B'})

    def test_rel_surface_weld_appears_in_both_specs(self):
        for spec in ('SPEC-A', 'SPEC-B'):
            self.assertEqual(self.summary[spec]['counts'].get(OK, 0), 2,
                             f'{spec} 시트에 두 용접점 모두 조건까지 채워져야 함')

    def test_geometry_duplicate_disambiguated_per_sheet(self):
        wb = openpyxl.load_workbook(self.out)
        cols_a = resolve_columns(wb['SPEC-A'])
        cols_b = resolve_columns(wb['SPEC-B'])
        row = first_data_row(wb['SPEC-A']) + 1   # 용접점 2 (겹치는 조합)
        self.assertEqual(wb['SPEC-A'].cell(row, cols_a['panels'][0]).value, 'PART-C1')
        self.assertEqual(wb['SPEC-B'].cell(row, cols_b['panels'][0]).value, 'PART-C2')


class TestWriteSpecReportsBySheet(unittest.TestCase):
    """write_spec_reports(weld_numbers_by_spec=...) - 입력 템플릿이 사양별로
    시트가 나뉘어 있으면(시트 이름 == 사양 이름), 그 시트에서 온 번호만
    해당 사양 시트에 써야 한다 - 시트 구분 없이 합쳐버리면 한 사양에만
    있어야 할 용접점이 다른 사양에도 새어 나간다(실제로 지적받음)."""

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        weld_csv, spec_xlsx, cond_xlsx = _make_spec_sheets_fixture(cls.tmpdir)
        cls.lookup = WeldConditionLookup(
            weld_csv, os.path.join(cls.tmpdir, 'no_master.csv'), cond_xlsx, spec_xlsx=spec_xlsx)
        cls.out = os.path.join(cls.tmpdir, 'result_by_sheet.xlsx')
        # SPEC-A 시트엔 용접점 1만, SPEC-B 시트엔 용접점 2만 있었다고 가정
        cls.summary = write_spec_reports(
            cls.out, cls.lookup,
            weld_numbers=['W720_TEST_0001', 'W720_TEST_0002'],
            weld_numbers_by_spec={'SPEC-A': ['W720_TEST_0001'], 'SPEC-B': ['W720_TEST_0002']})

    def test_each_spec_only_gets_its_own_sheet_numbers(self):
        wb = openpyxl.load_workbook(self.out)
        cols_a = resolve_columns(wb['SPEC-A'])
        cols_b = resolve_columns(wb['SPEC-B'])
        row = first_data_row(wb['SPEC-A'])
        # SPEC-A엔 용접점 1(PART-A/PART-B)만 있어야 하고 2행 이상 없어야 함
        self.assertEqual(wb['SPEC-A'].cell(row, cols_a['panels'][0]).value, 'PART-A')
        self.assertIsNone(wb['SPEC-A'].cell(row + 1, cols_a['panels'][0]).value)
        # SPEC-B엔 용접점 2(PART-C2/PART-D)만 있어야 함
        self.assertEqual(wb['SPEC-B'].cell(row, cols_b['panels'][0]).value, 'PART-C2')
        self.assertIsNone(wb['SPEC-B'].cell(row + 1, cols_b['panels'][0]).value)

    def test_summary_counts_reflect_single_weld_each(self):
        self.assertEqual(self.summary['SPEC-A']['counts'].get(OK, 0), 1)
        self.assertEqual(self.summary['SPEC-B']['counts'].get(OK, 0), 1)

    def test_non_spec_named_sheets_fall_back_to_full_list(self):
        """시트 이름이 실제 사양과 하나도 안 겹치면(사양별 템플릿이 아니면)
        기존처럼 전체 목록을 모든 사양에 시도해야 한다(회귀 방지)."""
        out = os.path.join(self.tmpdir, 'result_generic.xlsx')
        summary = write_spec_reports(
            out, self.lookup,
            weld_numbers=['W720_TEST_0001', 'W720_TEST_0002'],
            weld_numbers_by_spec={'그냥시트1': ['W720_TEST_0001']})
        self.assertEqual(summary['SPEC-A']['counts'].get(OK, 0), 2)
        self.assertEqual(summary['SPEC-B']['counts'].get(OK, 0), 2)


def _make_multi_sheet_upload_template(tmpdir, sheet_names):
    """실무자가 올린 것 같은 다중 시트 "용접조건표" 파일을 흉내 낸다 -
    TEMPLATE_XLSX의 '용접조건표' 시트를 sheet_names 개수만큼 복제한다."""
    path = os.path.join(tmpdir, 'uploaded_template.xlsx')
    wb = openpyxl.load_workbook(TEMPLATE_XLSX)
    base_ws = wb['용접조건표']
    for name in sheet_names:
        ws = wb.copy_worksheet(base_ws)
        ws.title = name
    wb.remove(base_ws)
    wb.save(path)
    return path


class TestWriteReportMultiSheet(unittest.TestCase):
    """write_report(weld_numbers_by_sheet=..., template_path=업로드파일) -
    실무자가 올린 "용접조건표" 파일 자체를 그대로 복사해서, 그 안에 이미
    있는 시트에만 결과를 채워야 한다(실제로 요청받음 - "이 파일을 고대로
    복사해서 복사한 파일에 결과만 채워달라"). 우리 내부 기본 템플릿을
    새로 쓰지 않는다."""

    def test_uploaded_file_is_copied_and_its_own_sheets_filled(self):
        with tempfile.TemporaryDirectory() as tmp:
            weld_points_csv = os.path.join(tmp, 'weld_points.csv')
            _write_weld_points_csv(weld_points_csv, [
                ('1', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
                ('2', 'WT_TEST_0002', 1, 'PN-B', 'SGACC', 0.8, 0),
            ])
            lookup = WeldConditionLookup(weld_points_csv, None, TEMPLATE_XLSX)
            upload_path = _make_multi_sheet_upload_template(tmp, ['SHEET_A', 'SHEET_B'])
            out = os.path.join(tmp, 'out.xlsx')
            summary = write_report(
                out, weld_numbers_by_sheet={
                    'SHEET_A': ['WT_TEST_0001'],
                    'SHEET_B': ['WT_TEST_0002'],
                },
                lookup=lookup, template_path=upload_path)
            self.assertEqual(set(summary.keys()), {'SHEET_A', 'SHEET_B'})
            wb = openpyxl.load_workbook(out)
            self.assertEqual(set(wb.sheetnames), {'SHEET_A', 'SHEET_B'})
            self.assertNotIn('용접조건표', wb.sheetnames)

    def test_sheet_not_present_in_upload_is_silently_skipped(self):
        """업로드 파일에 실제로 없는 시트 이름은(이론상 안 생겨야 하지만)
        새로 만들지 않고 조용히 건너뛰어야 한다 - 업로드 파일 구조를
        그대로 지키는 게 원칙이므로."""
        with tempfile.TemporaryDirectory() as tmp:
            weld_points_csv = os.path.join(tmp, 'weld_points.csv')
            _write_weld_points_csv(weld_points_csv, [
                ('1', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ])
            lookup = WeldConditionLookup(weld_points_csv, None, TEMPLATE_XLSX)
            upload_path = _make_multi_sheet_upload_template(tmp, ['SHEET_A'])
            out = os.path.join(tmp, 'out.xlsx')
            summary = write_report(
                out, weld_numbers_by_sheet={'NOT_IN_UPLOAD': ['WT_TEST_0001']},
                lookup=lookup, template_path=upload_path)
            self.assertEqual(summary, {})
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ['SHEET_A'], '업로드 파일 시트 구성 그대로 남아야 함')

    def test_single_sheet_input_keeps_flat_output(self):
        """시트 정보를 안 주면(예: CATPart 전체 처리, 업로드 템플릿 없음)
        기존처럼 내부 기본 템플릿의 '용접조건표' 시트 하나에 flat하게
        나와야 한다(회귀 방지)."""
        with tempfile.TemporaryDirectory() as tmp:
            weld_points_csv = os.path.join(tmp, 'weld_points.csv')
            _write_weld_points_csv(weld_points_csv, [
                ('1', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ])
            lookup = WeldConditionLookup(weld_points_csv, None, TEMPLATE_XLSX)
            out = os.path.join(tmp, 'out.xlsx')
            counts = write_report(out, weld_numbers=['WT_TEST_0001'], lookup=lookup)
            self.assertIn(OK, counts, 'flat 모양(상태별 건수)이어야 함')
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ['용접조건표'])


class TestNoStatusColoring(unittest.TestCase):
    """상태별 행 색칠(STATUS_FILL)을 뺐다 - 최종 결과가 제공받은 템플릿
    양식 그대로여야 한다는 요청에 따름. 데이터 행 서식은 템플릿 기준행
    (_apply_row_format)만 그대로 남아야 한다."""

    def test_data_row_fill_matches_template_reference_row(self):
        with tempfile.TemporaryDirectory() as tmp:
            weld_points_csv = os.path.join(tmp, 'weld_points.csv')
            # 조건 DB가 비어 있으니 NO_CONDITION - 예전엔 여기가 노란색으로 칠해졌음
            _write_weld_points_csv(weld_points_csv, [
                ('1', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ])
            empty_conditions = _make_condition_file(tmp, 'empty_cond.xlsx', [])
            lookup = WeldConditionLookup(weld_points_csv, None, empty_conditions)
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers=['WT_TEST_0001'], lookup=lookup)

            template_wb = openpyxl.load_workbook(TEMPLATE_XLSX)
            template_fill = template_wb['용접조건표'].cell(34, 1).fill

            out_wb = openpyxl.load_workbook(out)
            out_fill = out_wb['용접조건표'].cell(FIRST_DATA_ROW, 1).fill
            self.assertEqual(out_fill.fgColor.rgb, template_fill.fgColor.rgb)


class TestUnmatchedSheet(unittest.TestCase):
    """도면에서 아예 못 찾은 계열 번호는 메인 시트에 임의로 한 줄 채우지
    않고, 같은 파일의 "매칭 안됨" 시트로 따로 모아야 한다(실제로 요청받음)."""

    def _lookup_with_one_real_point(self, tmp):
        weld_points_csv = os.path.join(tmp, 'weld_points.csv')
        _write_weld_points_csv(weld_points_csv, [
            ('1', 'W720_TEST_SP6_SF2_0077', 1, 'PN-A', 'SPCC', 1.0, 0, 'rel_surface'),
        ])
        return WeldConditionLookup(weld_points_csv, None, TEMPLATE_XLSX)

    def test_write_report_skips_unmatched_and_lists_them_separately(self):
        with tempfile.TemporaryDirectory() as tmp:
            lookup = self._lookup_with_one_real_point(tmp)
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers=['0077', '9999'], lookup=lookup)

            wb = openpyxl.load_workbook(out)
            self.assertIn('매칭 안됨', wb.sheetnames)
            main_ws = wb['용접조건표']
            seq_col = resolve_columns(main_ws)['seq']
            # 메인 시트엔 매칭된 0077 한 줄만 있어야 하고, 9999는 없어야 함
            # (결과는 계열(LH/RH)이 아니라 타점순서 칸에 들어간다 - 계열 칸은
            # 실무자 입력용으로 비워두기로 함)
            self.assertIsNotNone(main_ws.cell(FIRST_DATA_ROW, seq_col).value)  # 타점순서 칸
            self.assertIsNone(main_ws.cell(FIRST_DATA_ROW + 1, seq_col).value, '못 찾은 건 메인 시트에 없어야 함')

            unmatched_ws = wb['매칭 안됨']
            unmatched_values = [row[0].value for row in unmatched_ws.iter_rows(min_row=2)]
            self.assertEqual(unmatched_values, ['9999'])

    def test_all_matched_means_no_unmatched_sheet(self):
        with tempfile.TemporaryDirectory() as tmp:
            lookup = self._lookup_with_one_real_point(tmp)
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers=['0077'], lookup=lookup)
            wb = openpyxl.load_workbook(out)
            self.assertNotIn('매칭 안됨', wb.sheetnames)

    def test_write_spec_reports_separates_unmatched_from_excluded(self):
        """진짜 "못 찾음"과 "그 사양엔 해당 없음"(정상적인 제외)을
        구분해야 한다 - 후자는 매칭 안됨 시트에 안 들어가야 함."""
        with tempfile.TemporaryDirectory() as tmp:
            weld_csv, spec_xlsx, cond_xlsx = _make_spec_sheets_fixture(tmp)
            lookup = WeldConditionLookup(
                weld_csv, os.path.join(tmp, 'no_master.csv'), cond_xlsx, spec_xlsx=spec_xlsx)
            out = os.path.join(tmp, 'out.xlsx')
            write_spec_reports(out, lookup, weld_numbers=['W720_TEST_0001', '9999'])

            wb = openpyxl.load_workbook(out)
            self.assertIn('매칭 안됨', wb.sheetnames)
            unmatched_values = [row[0].value for row in wb['매칭 안됨'].iter_rows(min_row=2)]
            self.assertEqual(unmatched_values, ['9999'], '진짜 못 찾은 것만 들어가야 함')


class TestImageManager(unittest.TestCase):
    """판넬 이미지 검색/크롭/삽입."""

    @classmethod
    def setUpClass(cls):
        cls.tmpdir = tempfile.mkdtemp()
        cls.img_dir = os.path.join(cls.tmpdir, 'images')
        os.makedirs(cls.img_dir, exist_ok=True)
        from PIL import Image as PILImage
        im = PILImage.new('RGBA', (200, 150), (0, 0, 0, 0))
        for x in range(40, 160):
            for y in range(30, 120):
                im.putpixel((x, y), (0, 120, 255, 255))
        im.save(os.path.join(cls.img_dir, 'PART-A_cropped.png'))

    def test_build_image_index_matches_by_first_token(self):
        index = image_manager.build_image_index(self.img_dir)
        self.assertIn('PART-A', index)

    def test_build_image_index_empty_dir_returns_empty(self):
        empty = os.path.join(self.tmpdir, 'no_such_dir')
        self.assertEqual(image_manager.build_image_index(empty), {})

    def test_crop_transparent_shrinks_canvas(self):
        src = os.path.join(self.img_dir, 'PART-A_cropped.png')
        dst = os.path.join(self.tmpdir, 'out.png')
        image_manager.crop_transparent_or_white(src, dst)
        from PIL import Image as PILImage
        with PILImage.open(dst) as cropped:
            self.assertLess(cropped.width, 200)
            self.assertLess(cropped.height, 150)

    def test_insert_panel_image_into_worksheet(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ok = image_manager.insert_panel_image(
            ws, 'E5', os.path.join(self.img_dir, 'PART-A_cropped.png'),
            max_width_px=92, max_height_px=68)
        self.assertTrue(ok)
        self.assertEqual(len(ws._images), 1)
        self.assertLessEqual(ws._images[0].width, 92)
        self.assertLessEqual(ws._images[0].height, 68)

    def test_insert_panel_image_centered(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.column_dimensions['E'].width = 20  # ~145 px
        ws.row_dimensions[5].height = 60      # 80 px
        ok = image_manager.insert_panel_image(
            ws, 'E5', os.path.join(self.img_dir, 'PART-A_cropped.png'),
            max_width_px=92, max_height_px=68)
        self.assertTrue(ok)
        img = ws._images[0]
        # OneCellAnchor의 _from marker에 0보다 큰 오프셋(중앙 정렬)이 설정되어야 함
        self.assertIsNotNone(img.anchor)
        self.assertGreater(img.anchor._from.colOff, 0)
        self.assertGreater(img.anchor._from.rowOff, 0)

    def test_insert_panel_image_centered_with_merged_cell(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        # 데이터 셀 M5:N5 (cols 13~14)이 2열 병합되어 있는 양식 시뮬레이션
        ws.merge_cells('M5:N5')
        ws.column_dimensions['M'].width = 10
        ws.column_dimensions['N'].width = 10
        ws.row_dimensions[5].height = 55
        ok = image_manager.insert_panel_image(
            ws, 'M5', os.path.join(self.img_dir, 'PART-A_cropped.png'),
            max_width_px=92, max_height_px=68)
        self.assertTrue(ok)
        img = ws._images[0]
        # M5:N5의 합산 너비 기준으로 가로 오프셋(colOff)이 계산되어야 함
        self.assertGreater(img.anchor._from.colOff, 0)

    def test_insert_panel_image_missing_file_returns_false(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ok = image_manager.insert_panel_image(ws, 'E5', os.path.join(self.tmpdir, 'nope.png'))
        self.assertFalse(ok)


class TestBackgroundRemoval(unittest.TestCase):
    """카티아 캡처 배경(짙은 그라디언트)을 배경 원본과의 diff로 지우는 기능.

    사용자가 실제로 캡처해보니 배경이 흰색이 아니라 crop_transparent_or_white로는
    거의 안 잘렸다 - 대신 판넬 없이 찍어둔 '빈 화면'과 비교해서 지운다.
    """

    @classmethod
    def setUpClass(cls):
        from PIL import Image as PILImage
        cls.tmpdir = tempfile.mkdtemp()
        cls.img_dir = os.path.join(cls.tmpdir, 'captured')
        os.makedirs(cls.img_dir, exist_ok=True)

        # 카티아 배경과 비슷하게 짙은 남색으로 채운다 (흰색이 아닌 게 핵심)
        bg_color = (20, 20, 60)
        size = (200, 150)

        bg = PILImage.new('RGB', size, bg_color)
        bg.save(os.path.join(cls.img_dir, '_background_reference.jpg'), quality=95)

        panel = bg.copy()
        for x in range(60, 140):
            for y in range(40, 110):
                panel.putpixel((x, y), (0, 150, 220))
        panel.save(os.path.join(cls.img_dir, 'PART-B.jpg'), quality=95)

        # 부품 안쪽에 배경과 거의 같은 색(그늘진 면)의 '섬'을 만든다 -
        # 가장자리와 안 이어져 있으니 배경으로 오인해 뚫으면 안 된다.
        panel_with_hole = panel.copy()
        for x in range(90, 110):
            for y in range(60, 90):
                panel_with_hole.putpixel((x, y), bg_color)
        panel_with_hole.save(os.path.join(cls.img_dir, 'PART-HOLE.jpg'), quality=95)

        # 배경과 완전히 동일한(=차이가 전혀 없는) 캡처 - 실제로 겪은 실패 사례
        bg.save(os.path.join(cls.img_dir, 'PART-EMPTY.jpg'), quality=95)

    def test_find_background_reference_found(self):
        ref = image_manager.find_background_reference(self.img_dir)
        self.assertIsNotNone(ref)
        self.assertEqual(ref.name, '_background_reference.jpg')

    def test_find_background_reference_missing(self):
        empty = os.path.join(self.tmpdir, 'no_ref')
        os.makedirs(empty, exist_ok=True)
        self.assertIsNone(image_manager.find_background_reference(empty))

    def test_build_image_index_skips_background_reference(self):
        index = image_manager.build_image_index(self.img_dir)
        self.assertIn('PART-B', index)
        self.assertNotIn('BACKGROUNDREFERENCE', index)

    def test_remove_background_crops_and_makes_transparent(self):
        from PIL import Image as PILImage
        src = os.path.join(self.img_dir, 'PART-B.jpg')
        ref = os.path.join(self.img_dir, '_background_reference.jpg')
        dst = os.path.join(self.tmpdir, 'out.png')
        image_manager.remove_background_by_reference(src, ref, dst)
        with PILImage.open(dst) as im:
            self.assertEqual(im.mode, 'RGBA')
            self.assertLess(im.width, 200)   # 부품 영역만큼 크롭됨
            self.assertLess(im.height, 150)
            corner_alpha = im.getpixel((0, 0))[3]
            self.assertEqual(corner_alpha, 0)   # 잘라낸 사각형 모서리는 배경이라 투명

    def test_remove_background_size_mismatch_raises(self):
        from PIL import Image as PILImage
        other = os.path.join(self.tmpdir, 'other_size.jpg')
        PILImage.new('RGB', (50, 50), (20, 20, 60)).save(other)
        ref = os.path.join(self.img_dir, '_background_reference.jpg')
        with self.assertRaises(ValueError):
            image_manager.remove_background_by_reference(other, ref, os.path.join(self.tmpdir, 'x.png'))

    def test_prepare_image_uses_background_ref_when_given(self):
        index = image_manager.build_image_index(self.img_dir)
        ref = image_manager.find_background_reference(self.img_dir)
        cache_dir = os.path.join(self.tmpdir, 'cache1')
        out = image_manager.prepare_image('PART-B', index, cache_dir, background_ref=ref)
        from PIL import Image as PILImage
        with PILImage.open(out) as im:
            self.assertEqual(im.mode, 'RGBA')
            self.assertLess(im.width, 200)

    def test_prepare_image_falls_back_without_background_ref(self):
        index = image_manager.build_image_index(self.img_dir)
        cache_dir = os.path.join(self.tmpdir, 'cache2')
        # background_ref 없이도(수동 이미지 폴더 상황) 예외 없이 뭔가는 돌려준다
        out = image_manager.prepare_image('PART-B', index, cache_dir, background_ref=None)
        self.assertIsNotNone(out)

    def test_interior_hole_is_also_made_transparent(self):
        """부품 안쪽에 배경과 색이 비슷한(그늘진) 면이 있으면 그 자리도 함께
        투명 처리돼야 한다 - 외곽 배경뿐 아니라 내부 홀까지 지우기로
        팀에서 결정했다(가장자리 연결 여부로 안 가림). 이전엔 반대로
        "안쪽은 안 뚫려야 한다"는 회귀 테스트였는데, 방침이 바뀌어 뒤집었다.
        """
        from PIL import Image as PILImage
        src = os.path.join(self.img_dir, 'PART-HOLE.jpg')
        ref = os.path.join(self.img_dir, '_background_reference.jpg')
        dst = os.path.join(self.tmpdir, 'hole_out.png')
        image_manager.remove_background_by_reference(src, ref, dst)
        with PILImage.open(dst) as im:
            # 원래 좌표 (100,75)는 부품 영역 안쪽의 '섬' - 크롭 좌표로 환산해서 확인
            # (크롭 bbox가 (56,36)~(144,114) 근방이므로 대략 안쪽 중심을 본다)
            cx, cy = im.width // 2, im.height // 2
            self.assertEqual(im.getpixel((cx, cy))[3], 0, '내부 홀도 투명해져야 함')

    def test_no_difference_from_background_raises(self):
        """배경과 완전히 같은(=차이 없는) 캡처는 예외를 던져야 한다 - 실제로
        판넬 하나가 이렇게 나왔다(Reframe/Show가 안 먹은 경우로 추정)."""
        src = os.path.join(self.img_dir, 'PART-EMPTY.jpg')
        ref = os.path.join(self.img_dir, '_background_reference.jpg')
        dst = os.path.join(self.tmpdir, 'empty_out.png')
        with self.assertRaises(ValueError):
            image_manager.remove_background_by_reference(src, ref, dst)

    def test_prepare_image_returns_none_when_background_removal_fails(self):
        """배경 원본이 있는데 지우기 실패하면(차이 없음 등) 흰배경 크롭으로
        폴백하지 않고 None을 돌려줘야 한다 - 이 배경은 흰색이 아니라서 그
        폴백도 못 자르고 원본(트리 포함)을 그대로 내보내게 되기 때문."""
        index = image_manager.build_image_index(self.img_dir)
        ref = image_manager.find_background_reference(self.img_dir)
        cache_dir = os.path.join(self.tmpdir, 'cache3')
        out = image_manager.prepare_image('PART-EMPTY', index, cache_dir, background_ref=ref)
        self.assertIsNone(out)


def _make_minimal_upload_template(tmpdir, name='minimal_upload.xlsx'):
    """비고/판넬조합/겹수/용접점 정보 칸이 아예 없는 실제 템플릿(REINF SIDE
    OTR 등)을 흉내 낸다. "건수비"가 아니라 "권수비"로 적는다 - 실제 템플릿
    표기 그대로(실제로 겪음: 코드가 '건수비'만 찾고 있어서 못 찾고 있었음)."""
    path = os.path.join(tmpdir, name)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'SHEET1'
    headers = {1: '타점순서', 2: 'PNL①', 3: '재질①', 4: '판두께①', 5: '권수비'}
    for col, label in headers.items():
        ws.cell(row=1, column=col).value = label
    wb.save(path)
    return path


class TestRatioAlias(unittest.TestCase):
    """실제 템플릿은 "건수비"가 아니라 "권수비"로 적혀 있다 - 별칭으로
    찾아야 한다(실제로 못 찾고 있던 것을 발견해 고침)."""

    def test_ratio_alias_is_found(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = _make_minimal_upload_template(tmp)
            wb = openpyxl.load_workbook(path)
            cols = resolve_columns(wb['SHEET1'])
            self.assertIsNotNone(cols['ratio'], '"권수비" 표기를 못 찾음')


class TestAutoInsertColumns(unittest.TestCase):
    """비고/용접점 정보/판넬조합/겹수 칸이 업로드 템플릿에 없으면 "권수비"
    칸 옆에 자동으로 새로 만들어 채워야 한다(실제로 요청받음)."""

    def test_missing_columns_are_inserted_next_to_ratio_and_filled(self):
        with tempfile.TemporaryDirectory() as tmp:
            upload_path = _make_minimal_upload_template(tmp)
            weld_points_csv = os.path.join(tmp, 'weld_points.csv')
            _write_weld_points_csv(weld_points_csv, [
                ('1', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0, 'rel_surface'),
            ])
            lookup = WeldConditionLookup(weld_points_csv, None, TEMPLATE_XLSX)
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers_by_sheet={'SHEET1': ['WT_TEST_0001']},
                        lookup=lookup, template_path=upload_path)

            wb = openpyxl.load_workbook(out)
            ws = wb['SHEET1']
            cols = resolve_columns(ws)
            # 권수비(5번 칸) 바로 뒤 6~12번 칸에 순서대로 새로 생겨야 한다
            self.assertEqual(cols['ratio'], 5)
            self.assertEqual(cols['note'], 6)
            self.assertEqual(cols['cond_status'], 7)
            self.assertEqual(cols['cond_ref'], 8)
            self.assertEqual(cols['panel_method'], 9)
            self.assertEqual(cols['weld_info'], 10)
            self.assertEqual(cols['combo'], 11)
            self.assertEqual(cols['panel_count'], 12)
            # 헤더 라벨이 권수비와 같은 행(1행)에 붙어야 한다
            self.assertEqual(ws.cell(1, 6).value, '비고')
            self.assertEqual(ws.cell(1, 7).value, '용접 조건')
            self.assertEqual(ws.cell(1, 8).value, '용접점 참조')
            self.assertEqual(ws.cell(1, 9).value, '판넬 조합\n분류 방식')
            self.assertEqual(ws.cell(1, 10).value, '용접점 정보')
            self.assertEqual(ws.cell(1, 11).value, '판넬 조합')
            self.assertEqual(ws.cell(1, 12).value, '겹수')
            # 실제 값도 채워져야 한다
            self.assertEqual(ws.cell(2, 10).value, 'WT_TEST_0001')
            self.assertEqual(ws.cell(2, 11).value, 'PN-A')
            # 비고(6번 칸)는 이제 항상 공란이다 - 용접점 전체 이름은 '용접점
            # 정보'(10번 칸, 위에서 이미 확인), 조건 출처는 '용접점 참조'(8번
            # 칸)로 분리됐다(팀장 커밋 7f6609f).
            self.assertIsNone(ws.cell(2, 6).value)

    def test_rerun_does_not_duplicate_columns(self):
        """같은 파일로 두 번 돌려도(재실행) 칸이 매번 새로 늘어나면 안 된다 -
        write_report은 매번 template_path를 복사해서 새로 시작하므로 이미
        자연히 지켜지지만, 회귀 확인용으로 명시적으로 고정해 둔다."""
        with tempfile.TemporaryDirectory() as tmp:
            upload_path = _make_minimal_upload_template(tmp)
            weld_points_csv = os.path.join(tmp, 'weld_points.csv')
            _write_weld_points_csv(weld_points_csv, [
                ('1', 'WT_TEST_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ])
            lookup = WeldConditionLookup(weld_points_csv, None, TEMPLATE_XLSX)
            for _ in range(2):
                out = os.path.join(tmp, 'out.xlsx')
                write_report(out, weld_numbers_by_sheet={'SHEET1': ['WT_TEST_0001']},
                            lookup=lookup, template_path=upload_path)
            wb = openpyxl.load_workbook(out)
            ws = wb['SHEET1']
            self.assertEqual(ws.max_column, 12, '원본 템플릿은 안 바뀌므로 매번 5+7=12칸이어야 함')


class TestDecimalSeries(unittest.TestCase):
    """CATIA는 같은 파트에서 이름이 겹치면 뒤에 .1 을 자동으로 붙인다
    (71610 도면: 0187 은 COMMOM 폴더에, 0187.1 은 CN8N 폴더에 있고
    좌표·판넬이 전부 같다). 소수점을 못 읽으면 '...0187.1' 에서 뒤의 '1'만
    남아, 조건표의 '0187.1' 과 안 맞는 것은 물론이고 소수점 용접점이 여러 개면
    전부 '1'로 뭉쳐서 멀쩡한 '0001' 까지 '계열 번호 중복'으로 죽는다."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.csv = os.path.join(self.tmp.name, 'p.csv')
        _write_weld_points_csv(self.csv, [
            ('1', 'W720_X_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('1', 'W720_X_0001', 2, 'PN-B', 'SPCC', 1.0, 0),
            ('187', 'W720_X_0187', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('187', 'W720_X_0187', 2, 'PN-B', 'SPCC', 1.0, 0),
            ('187.1', 'W720_X_0187.1', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('187.1', 'W720_X_0187.1', 2, 'PN-B', 'SPCC', 1.0, 0),
            ('188.1', 'W720_X_0188.1', 1, 'PN-A', 'SPCC', 1.0, 0),
            ('188.1', 'W720_X_0188.1', 2, 'PN-B', 'SPCC', 1.0, 0),
        ])
        self.lookup = WeldConditionLookup(self.csv, None, TEMPLATE_XLSX)

    def tearDown(self):
        self.tmp.cleanup()

    def test_weld_point_no_keeps_decimal(self):
        from weld_point_db import weld_point_no
        self.assertEqual(weld_point_no('W720_X_0187.1'), '0187.1')
        self.assertEqual(weld_point_no('W720_X_0187'), '0187')

    def test_decimal_series_is_found(self):
        for q in ('0187.1', '187.1', '0188.1'):
            with self.subTest(q=q):
                self.assertNotEqual(self.lookup.lookup(q).status, NO_WELD_POINT)

    def test_plain_series_not_poisoned_by_decimals(self):
        """0001 은 소수점 용접점들과 무관하게 그대로 찾아져야 한다."""
        result = self.lookup.lookup('0001')
        self.assertNotEqual(result.status, AMBIGUOUS_SERIES,
                            '0187.1/0188.1 이 1 로 뭉개져 0001 을 죽이면 안 된다')
        self.assertEqual(result.weld_no, 'W720_X_0001')

    def test_decimal_and_base_are_different_points(self):
        self.assertEqual(self.lookup.lookup('0187').weld_no, 'W720_X_0187')
        self.assertEqual(self.lookup.lookup('0187.1').weld_no, 'W720_X_0187.1')


class TestSeriesTextPreserved(unittest.TestCase):
    """실무자가 계열 칸에 적은 표기를 그대로 돌려준다. 조회에 성공하면
    result.weld_no 가 도면 용접번호로 바뀌는데, 거기서 뒷자리를 뽑으면
    "11" 로 적어 넣은 사람에게 "0011" 이 돌아간다(실제로 지적받음)."""

    def test_input_notation_is_returned_as_is(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, 'p.csv')
            _write_weld_points_csv(csv_path, [
                ('11', 'W720_X_0011', 1, 'PN-A', 'SPCC', 1.0, 0, 'rel_surface'),
                ('11', 'W720_X_0011', 2, 'PN-B', 'SPCC', 1.0, 0, 'rel_surface'),
            ])
            lookup = WeldConditionLookup(csv_path, None, TEMPLATE_XLSX)
            upload = _make_minimal_upload_template(tmp)
            for typed in ('11', '0011', '011'):
                with self.subTest(typed=typed):
                    out = os.path.join(tmp, f'out_{typed}.xlsx')
                    write_report(out, weld_numbers_by_sheet={'SHEET1': [typed]},
                                 lookup=lookup, template_path=upload)
                    ws = openpyxl.load_workbook(out)['SHEET1']
                    cols = resolve_columns(ws)
                    col = cols['seq'] or cols['lh']
                    self.assertEqual(str(ws.cell(2, col).value), typed,
                                     '적어 넣은 표기 그대로 나와야 한다')


class TestPanelCountNotFormula(unittest.TestCase):
    """겹수를 COUNTA(PNL①~④)로 세면 안 된다 - PNL 칸에 판넬 이미지가
    들어가면 이미지는 셀 위에 떠 있는 개체라 셀 값이 비고, COUNTA가 0을
    돌려준다(실제로 겪음 - 이미지가 들어간 결과물은 겹수가 전부 0이었다)."""

    def test_panel_count_is_a_number_not_counta(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, 'p.csv')
            _write_weld_points_csv(csv_path, [
                ('1', 'WT_X_0001', 1, 'PN-A', 'SPCC', 1.0, 0, 'rel_surface'),
                ('1', 'WT_X_0001', 2, 'PN-B', 'SPCC', 1.0, 0, 'rel_surface'),
                ('1', 'WT_X_0001', 3, 'PN-C', 'SPCC', 1.0, 0, 'rel_surface'),
            ])
            lookup = WeldConditionLookup(csv_path, None, TEMPLATE_XLSX)
            upload = _make_minimal_upload_template(tmp)
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers_by_sheet={'SHEET1': ['WT_X_0001']},
                         lookup=lookup, template_path=upload)
            ws = openpyxl.load_workbook(out)['SHEET1']
            value = ws.cell(2, resolve_columns(ws)['panel_count']).value
            self.assertNotIsInstance(value, str,
                                     '수식이면 이미지가 들어갔을 때 0이 된다')
            self.assertEqual(value, 3)


class TestSpecInputRequiredRespectsSpec(unittest.TestCase):
    """사양표를 넣어 조합이 어느 사양에 성립하는지까지 확인됐다면
    "사양표 입력 필수"를 띄우지 않는다 - 사양표를 넣었는데도 그대로 뜨면
    무엇을 더 하라는 건지 알 수 없다(실제로 지적받음)."""

    def _result(self, sources, spec_matches):
        from generate_report import _needs_spec_input

        class _P:
            def __init__(self, s):
                self.source = s

        class _Point:
            def __init__(self, ss):
                self.panels = [_P(s) for s in ss]

        class _R:
            def __init__(self, ss, sm):
                self.weld_point = _Point(ss)
                self.spec_matches = sm
        return _needs_spec_input(_R(sources, spec_matches))

    def test_rel_surface_never_needs_spec(self):
        self.assertFalse(self._result(['rel_surface', 'rel_surface'], ()))

    def test_geometry_without_spec_needs_it(self):
        self.assertTrue(self._result(['surface', 'surface'], ()))

    def test_geometry_with_spec_match_does_not(self):
        self.assertFalse(self._result(['surface', 'surface'], ('SPEC_A',)))

    def test_no_source_info_stays_silent(self):
        """판정 정보가 없는 구 추출본은 판단을 보류한다."""
        self.assertFalse(self._result(['', ''], ()))


class TestInPlaceUsesSpecFilter(unittest.TestCase):
    """GUI 기본 경로(_write_report_in_place)도 시트 이름이 사양 이름과
    같으면 사양 필터를 타야 한다. 예전엔 시트 이름과 무관하게 사양 구분
    없는 조회만 해서, 사양별 시트에 똑같은 판넬 조합이 복사됐다."""

    def test_sheet_named_like_spec_uses_lookup_for_spec(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path, spec_path, cond_path = _make_spec_sheets_fixture(tmp)
            lookup = WeldConditionLookup(csv_path, None, cond_path, spec_xlsx=spec_path)
            from spec_filter import spec_list
            spec_name = spec_list(lookup.specs)[0]
            upload = _make_multi_sheet_upload_template(tmp, [spec_name])
            calls = []
            original = lookup.lookup_for_spec
            lookup.lookup_for_spec = lambda w, s: (calls.append((w, s)), original(w, s))[1]
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers_by_sheet={spec_name: lookup.all_weld_numbers()},
                         lookup=lookup, template_path=upload)
            self.assertTrue(calls, '시트 이름이 사양 이름이면 lookup_for_spec 을 써야 한다')
            self.assertTrue(all(s == spec_name for _, s in calls))


class TestReadOnlyTemplate(unittest.TestCase):
    """shutil.copy 는 원본의 권한 비트까지 가져온다 - 실무자가 읽기전용
    파일을 올리면 복사본도 읽기전용이 되어 저장할 때 PermissionError 로
    죽는다(실제로 겪음)."""

    def test_read_only_template_still_saves(self):
        import stat as _stat
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, 'p.csv')
            _write_weld_points_csv(csv_path, [
                ('1', 'WT_X_0001', 1, 'PN-A', 'SPCC', 1.0, 0),
                ('1', 'WT_X_0001', 2, 'PN-B', 'SPCC', 1.0, 0),
            ])
            lookup = WeldConditionLookup(csv_path, None, TEMPLATE_XLSX)
            upload = _make_minimal_upload_template(tmp)
            os.chmod(upload, _stat.S_IRUSR)          # 읽기 전용으로
            out = os.path.join(tmp, 'out.xlsx')
            write_report(out, weld_numbers_by_sheet={'SHEET1': ['WT_X_0001']},
                         lookup=lookup, template_path=upload)
            self.assertTrue(os.path.exists(out))
            os.chmod(upload, _stat.S_IRUSR | _stat.S_IWUSR)   # 정리용


if __name__ == '__main__':
    unittest.main()
