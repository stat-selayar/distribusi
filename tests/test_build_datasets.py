import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

import datetime
import glob
import tempfile
from unittest import mock

import fitz
import openpyxl

from build_datasets import (RAW_DIR, VHTS_PUB_2023_GLOB, VHTS_REKAP_GLOB, VHTS_TPK_CSV, add_tpk_change, hotel_formula_diffs, hotel_record_from_row,
                            jampea_doc_rows, jampea_records_from_rows, merge_hotel_records, read_vhts_pdf_2023, read_vhts_rekap,
                            jampea_rows_from_sheet, jampea_total_diffs, normalize_komoditas, parse_id_number,
                            parse_jampea_pdf, parse_jampea_words_pdf, parse_period_from_path, read_vhts_tpk, simopel_pdf_records,
                            simopel_port_name, simopel_records_from_rows, simopel_rows_from_boxes, simopel_total_diffs,
                            port_vehicles_monthly, solve_hotel_counts, build_fact_rekap, parse_transcribed_cargo,
                            transcribed_simopel_records, read_transcriptions, TRANSKRIPSI_DIR)


class ParsePeriodFromPathTest(unittest.TestCase):
    def test_month_name_with_year_in_filename(self):
        path = 'Jampea/2026/LAP. OPS. UPP JAMPEA PERIODE MEI 2026.pdf'
        self.assertEqual(parse_period_from_path(path), (2026, 5))

    def test_numeric_month_prefix(self):
        for bulan in (1, 2, 4):
            path = f'Jampea/2026/2026_{bulan:02d}_730104_JAMPEA.pdf'
            self.assertEqual(parse_period_from_path(path), (2026, bulan))

    def test_year_falls_back_to_parent_directory(self):
        path = 'Jampea/2026/LAPORAN OPERASIONAL JUNI.pdf'
        self.assertEqual(parse_period_from_path(path), (2026, 6))

    def test_unrecognised_month_is_not_defaulted_to_january(self):
        path = 'Jampea/2026/LAPORAN OPERASIONAL.pdf'
        self.assertEqual(parse_period_from_path(path), (2026, None))


class ParseIdNumberTest(unittest.TestCase):
    def test_indonesian_and_plain_formats(self):
        self.assertEqual(parse_id_number('2.097'), 2097.0)
        self.assertEqual(parse_id_number('1.150'), 1150.0)
        self.assertEqual(parse_id_number('1,5'), 1.5)
        self.assertEqual(parse_id_number('22,00'), 22.0)
        self.assertEqual(parse_id_number('21.63'), 21.63)
        self.assertEqual(parse_id_number('842'), 842.0)

    def test_non_numbers_are_none(self):
        for s in ('-', '', None, '######', 'SEMEN'):
            self.assertIsNone(parse_id_number(s))


def make_jampea_pdf():
    """A one-page report with 36 vertical rules (35 columns) and text placed per column."""
    edges = [100 + 24 * i for i in range(36)]
    doc = fitz.open()
    page = doc.new_page(width=1000, height=300)
    for x in edges:
        page.draw_line((x, 40), (x, 260))

    def put(y, **cols):
        for col, text in cols.items():
            page.insert_text((edges[int(col[1:])] + 1, y), text, fontsize=4)

    put(100, c0='1', c1='KAPALA', c2='RI', c4='21,63', c5='22', c7='01-06-26', c9='BULUKUMBA',
        c12='KLM', c13='02-06-26', c15='SELAYAR', c16='LPG', c17='27', c20='BERAS', c21='1,5',
        c28='3', c29='4')
    put(103, c16='SEMEN', c17='16')
    put(106, c17='296', c21='152')  # unlabelled section subtotal
    put(109, c1='JUMLAH', c17='999')
    put(112, c0='#', c1='KAPALB', c16='-', c17='-')
    return doc


class JampeaWordsPdfTest(unittest.TestCase):
    def test_vessels_split_and_subtotals_ignored(self):
        recs = parse_jampea_words_pdf(make_jampea_pdf(), 2026, 6)
        self.assertEqual([r['nama_kapal'] for r in recs], ['KAPALA', 'KAPALB'])
        a = recs[0]
        self.assertEqual((a['tahun'], a['bulan'], a['tipe_kapal']), (2026, 6, 'KLM'))
        self.assertEqual((a['gt'], a['loa']), (22.0, 21.63))
        self.assertEqual((a['penumpang_turun'], a['penumpang_naik']), (3, 4))
        self.assertEqual((a['barang_bongkar_ton'], a['barang_muat_ton']), (43.0, 1.5))
        self.assertEqual(a['jenis_barang_bongkar'], ['LPG', 'SEMEN'])
        self.assertEqual((a['pelabuhan_asal'], a['pelabuhan_tujuan']), ('BULUKUMBA', 'SELAYAR'))

    def test_page_without_ruled_table_gives_no_records(self):
        doc = fitz.open()
        doc.new_page().insert_text((50, 50), 'LAPORAN', fontsize=10)
        self.assertEqual(parse_jampea_words_pdf(doc, 2026, 6), [])


JUNE_PDF = os.path.join(RAW_DIR, 'Jampea/2026/LAPORAN OPERASIONAL JUNI.pdf')


@unittest.skipUnless(os.path.exists(JUNE_PDF), 'raw data not available')
class JampeaJuneRealFileTest(unittest.TestCase):
    def test_first_vessel_and_count(self):
        recs = parse_jampea_words_pdf(fitz.open(JUNE_PDF), 2026, 6)
        self.assertEqual(len(recs), 163)
        first = recs[0]
        self.assertEqual((first['nama_kapal'], first['tanggal_tiba']), ('REZKY AQILA', '01-06-26'))
        self.assertEqual((first['barang_bongkar_ton'], first['barang_muat_ton']), (27.0, 17.0))



MAY_2025_PDF = os.path.join(RAW_DIR, 'Jampea/2025/5. LAP. OPS. UPP JAMPEA PERIODE MEI 2025.pdf')


@unittest.skipUnless(os.path.exists(MAY_2025_PDF), 'raw data not available')
class JampeaTablePdfRealFileTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.recs = parse_jampea_pdf(fitz.open(MAY_2025_PDF), 2025, 5)

    def test_continuation_rows_are_counted(self):
        # SUMBER SURYA 02, arrived 03-05-25: unloads B.CAMPURAN 3 + BBM 2 + LPG 1, loads BERAS 4 + KOPRA 3 + LPG 1.
        rec = next(r for r in self.recs if r['nama_kapal'] == 'SUMBER SURYA 02' and r['tanggal_tiba'] == '03-05-25')
        self.assertEqual((rec['barang_bongkar_ton'], rec['barang_muat_ton']), (6.0, 8.0))
        self.assertEqual(rec['jenis_barang_bongkar'], ['B.CAMPURAN', 'BBM', 'LPG'])

    def test_column_number_row_is_not_a_vessel(self):
        self.assertEqual([r['nama_kapal'] for r in self.recs if not any(ch.isalpha() for ch in r['nama_kapal'])], [])

    def test_totals_match_report_grand_total(self):
        # JUMLAH TOTAL row of the report: unloaded 960 t, loaded 431 t, 0 animals unloaded, 388 loaded.
        # The report displays rounded sums; loaded cargo includes IKAN HIDUP 0,5, so the exact sum is 430.5.
        self.assertEqual(round(sum(r['barang_bongkar_ton'] for r in self.recs), 3), 960.0)
        self.assertEqual(round(sum(r['barang_muat_ton'] for r in self.recs), 3), 430.5)
        self.assertEqual(sum(r['hewan_turun_ekor'] for r in self.recs), 0)
        self.assertEqual(sum(r['hewan_naik_ekor'] for r in self.recs), 388)



JAN_2026_PDF = os.path.join(RAW_DIR, 'Jampea/2026/2026_01_730104_JAMPEA.pdf')


@unittest.skipUnless(os.path.exists(JAN_2026_PDF), 'raw data not available')
class JampeaPageBreakRealFileTest(unittest.TestCase):
    def test_cargo_rows_continue_across_page_break(self):
        # TIGA PUTRI BONERATE: B. CAMP 3, BBM 5, BERAS 3 on one page; ELPIJI 3, KURSI 1 after
        # JUMLAH DIPINDAHKAN / column numbers / JUMLAH PINDAHAN on the next.
        recs = parse_jampea_pdf(fitz.open(JAN_2026_PDF), 2026, 1)
        rec = next(r for r in recs if r['nama_kapal'].startswith('TIGA PUTRI'))
        self.assertEqual(rec['barang_bongkar_ton'], 15.0)
        self.assertEqual(rec['jenis_barang_bongkar'], ['B. CAMP', 'BBM', 'BERAS', 'ELPIJI', 'KURSI'])
        self.assertEqual(sum(r['barang_bongkar_ton'] for r in recs), 1082.0)


JAMPEA_2025_PDF = sorted(glob.glob(os.path.join(RAW_DIR, 'Jampea/2025/*.pdf')))
OCT_2026_JAMPEA_PDF = os.path.join(RAW_DIR, 'Jampea/2026/10. OPERASIONAL OKTOBER 2026.pdf')


@unittest.skipUnless(JAMPEA_2025_PDF and os.path.exists(OCT_2026_JAMPEA_PDF), 'raw data not available')
class JampeaVehiclesRealFileTest(unittest.TestCase):
    def test_vehicles_match_report_grand_total(self):
        for path in JAMPEA_2025_PDF + [OCT_2026_JAMPEA_PDF]:
            tahun, bulan = parse_period_from_path(path)
            rows = jampea_doc_rows(fitz.open(path))
            diffs = jampea_total_diffs(jampea_records_from_rows(rows, tahun, bulan), rows)
            with self.subTest(file=os.path.basename(path)):
                self.assertEqual([d for d in diffs if d[0].startswith(('motor', 'mobil'))], [])

    def test_october_2026_motorcycles(self):
        recs = parse_jampea_pdf(fitz.open(OCT_2026_JAMPEA_PDF), 2026, 10)
        self.assertEqual((sum(r['motor_turun'] for r in recs), sum(r['motor_naik'] for r in recs)), (71, 106))
        arwin = next(r for r in recs if r['nama_kapal'] == 'ARWIN SAPUTRA 03' and r['tanggal_tiba'] == '14-10-26')
        self.assertEqual((arwin['motor_turun'], arwin['motor_naik']), (20, 6))


def jampea_row(**cols):
    """A 35-cell report row with the given cells set, e.g. jampea_row(c0='1', c1='KAPAL')."""
    row = [''] * 35
    for col, text in cols.items():
        row[int(col[1:])] = text
    return row


class JampeaRecordsFromRowsTest(unittest.TestCase):
    def test_sections_and_cargo_lines(self):
        rows = [
            jampea_row(c0='WILKER BONERATE'),
            jampea_row(c0='A', c1='PELAYARAN RAKYAT'),
            jampea_row(c0='1', c1='KAPALA', c16='SEMEN', c17='80', c20='KOPRA', c21='1,5', c22='SAPI', c23='7',
                       c30='GC', c31='103'),
            jampea_row(c16='BBM', c17='2', c22='KERBAU', c23='4'),
            jampea_row(c17='82', c21='1', c23='11', c28='0', c29='0'),
            jampea_row(c0='➔', c1='FERRY'),
            jampea_row(c0='1', c1='KAPALB', c16='-', c17='-', c20='NIHIL', c21='NIHIL'),
        ]
        a, b = jampea_records_from_rows(rows, 2025, 5)
        self.assertEqual((a['wilker'], a['jenis_pelayaran']), ('Wilker Bonerate', 'Pelayaran Rakyat'))
        self.assertEqual((b['wilker'], b['jenis_pelayaran']), ('Wilker Bonerate', 'Ferry'))
        self.assertEqual([(m['arah'], m['kategori'], m['komoditas_asli'], m['jumlah']) for m in a['muatan']], [
            ('bongkar', 'barang', 'SEMEN', 80.0), ('muat', 'barang', 'KOPRA', 1.5), ('muat', 'hewan', 'SAPI', 7.0),
            ('lanjutan', 'barang', 'GC', 103.0), ('bongkar', 'barang', 'BBM', 2.0), ('muat', 'hewan', 'KERBAU', 4.0)])
        # Through cargo is kept as a cargo line but not counted as unloaded or loaded.
        self.assertEqual((a['barang_bongkar_ton'], a['barang_muat_ton'], a['hewan_naik_ekor']), (82.0, 1.5, 11))
        self.assertEqual(b['muatan'], [])

    def test_vessel_with_unreadable_number_is_kept(self):
        # October 2026 report: the 8th vessel's number is printed as "S".
        vessel = dict(c2='RI', c5='28', c7='01-10-26', c13='07-10-26')
        recs = jampea_records_from_rows([
            jampea_row(c0='A', c1='PELAYARAN RAKYAT'),
            jampea_row(c0='7', c1='NEW SELSABIEL', c16='SOLAR', c17='40', **vessel),
            jampea_row(c0='S', c1='CAHAYA CEMERLANG', c16='B.CAMPURAN', c17='3', c22='KERBAU', c23='4', **vessel),
            jampea_row(c16='LPG', c17='1'),
        ], 2026, 10)
        self.assertEqual([r['nama_kapal'] for r in recs], ['NEW SELSABIEL', 'CAHAYA CEMERLANG'])
        self.assertEqual((recs[1]['barang_bongkar_ton'], recs[1]['hewan_naik_ekor']), (4.0, 4))

    def test_passengers_on_an_unnumbered_second_row_are_counted(self):
        # October 2026 report: SABUK NUSANTARA-85 has a second row without number or dates, and the subtotal includes it.
        recs = jampea_records_from_rows([
            jampea_row(c0='9', c1='SABUK NUSANTARA-85', c2='RI', c5='2097', c7='26-10-26', c28='34', c29='163'),
            jampea_row(c1='SABUK NUSANTARA-85', c16='GC', c17='1', c28='42', c29='12'),
            jampea_row(c17='21', c28='1.372', c29='816'),
        ], 2026, 10)
        self.assertEqual([(r['penumpang_turun'], r['penumpang_naik'], r['barang_bongkar_ton']) for r in recs],
                         [(76, 175, 1.0)])

    def test_vehicles_are_read_without_through_vehicles(self):
        # Columns 24-27: cars off/on, motorcycles off/on. Columns 32-33 are vehicles staying aboard (lanjutan).
        recs = jampea_records_from_rows([
            jampea_row(c0='1', c1='TAKABONERATE', c24='1', c25='-', c26='6', c27='2', c32='3', c33='9'),
            jampea_row(c16='SEMEN', c17='2', c26='2', c27='1'),
            jampea_row(c17='2', c24='1', c25='0', c26='8', c27='3', c28='0'),
        ], 2026, 9)
        self.assertEqual([(r['mobil_turun'], r['mobil_naik'], r['motor_turun'], r['motor_naik']) for r in recs],
                         [(1, 0, 8, 3)])
        # The report has no truck column.
        self.assertEqual((recs[0]['truk_turun'], recs[0]['truk_naik']), ('', ''))

    def test_quantity_with_unit_or_overflowing_type_text(self):
        # The type text can spill into the quantity cell ('PERALATAN PANCAN' + 'G 100'); units can be appended.
        rows = [jampea_row(c0='1', c1='KAPALA', c30='PERALATAN PANCAN', c31='G 100'),
                jampea_row(c31='25M3')]
        (a,) = jampea_records_from_rows(rows, 2025, 11)
        self.assertEqual([(m['komoditas_asli'], m['jumlah']) for m in a['muatan']],
                         [('PERALATAN PANCANG', 100.0), ('', 25.0)])

    def test_tonnage_entered_in_kilograms_is_converted(self):
        # A single cargo line of 238.080 'ton' is impossible at these ports; it is kilograms.
        rows = [jampea_row(c0='1', c1='KAPALA', c16='PIPA 508', c17='238.080'),
                jampea_row(c16='SEMEN', c17='40')]
        (a,) = jampea_records_from_rows(rows, 2025, 11)
        self.assertAlmostEqual(a['barang_bongkar_ton'], 278.08)
        self.assertEqual(a['muatan'][0]['catatan'], 'nilai laporan 238.080 dianggap kg')
        self.assertEqual(a['muatan'][1]['catatan'], '')


class JampeaSheetRowsTest(unittest.TestCase):
    def test_cells_become_report_text(self):
        ws = openpyxl.Workbook().active
        ws.append([1, 'HARAPAN KITA', 'RI', None, '28.75', 118, None, datetime.datetime(2026, 3, 3),
                   '05.30', 'TANJUNG PERAK'] + [None] * 6 + ['SEMEN', 14, '-', '-', 'KOPRA', 2.5]
                  + [None] * 13 + ['extra column'])
        (row,) = jampea_rows_from_sheet(ws)
        self.assertEqual(len(row), 35)
        self.assertEqual(row[:10], ['1', 'HARAPAN KITA', 'RI', '', '28.75', '118', '', '03-03-26', '05.30',
                                    'TANJUNG PERAK'])
        self.assertEqual(row[16:22], ['SEMEN', '14', '-', '-', 'KOPRA', '2.5'])
        self.assertEqual(parse_id_number(row[21]), 2.5)

    def test_thousands_read_as_decimals_are_restored(self):
        # The workbook was converted from the PDF, so '2.097' (GT 2097) is stored as the float 2.097.
        ws = openpyxl.Workbook().active
        ws.append([4, 'SABUK NUSANTARA-85', 'RI', 'PT.PELNI', '68.50', 2.097])
        (row,) = jampea_rows_from_sheet(ws)
        self.assertEqual(parse_id_number(row[5]), 2097.0)


MAR_2026_XLSX = os.path.join(RAW_DIR, 'Jampea/2026/2026_03_730104_JAMPEA.xlsx')


@unittest.skipUnless(os.path.exists(MAR_2026_XLSX), 'raw data not available')
class JampeaExcelRealFileTest(unittest.TestCase):
    def test_first_vessel_cargo(self):
        ws = openpyxl.load_workbook(MAR_2026_XLSX, read_only=True, data_only=True).worksheets[0]
        recs = jampea_records_from_rows(jampea_rows_from_sheet(ws), 2026, 3)
        rec = next(r for r in recs if r['nama_kapal'] == 'SUMBER SURYA 02')
        self.assertEqual(rec['tanggal_tiba'], '27-02-26')
        self.assertEqual((rec['barang_bongkar_ton'], rec['barang_muat_ton'], rec['hewan_naik_ekor']), (25.0, 10.0, 11))


def simopel_boxes(*words):
    """Word boxes on a 41-column table whose columns are 10 pt wide: (column, y, text)."""
    return [(col * 10 + 1, y, text) for col, y, text in words]


class SimopelRowsFromBoxesTest(unittest.TestCase):
    EDGES = [i * 10 for i in range(42)]

    def test_wrapped_cells_and_cargo_lines(self):
        # Departure date and time wrap around the vessel line; "HEAD TRUCK" wraps around its quantity.
        rows = simopel_rows_from_boxes(simopel_boxes(
            (8, 97, '13-10-2026'),
            (0, 100, '1'), (1, 100, 'JUSMA'), (1, 100, 'JAYA'), (6, 100, '7/10/2026'), (6, 100, '20:30'), (4, 100, '21'), (18, 100, '12'),
            (8, 103, '14:30:00'), (8, 103, '14-10-2026'),
            (10, 104, 'HEAD'), (0, 106, '2'), (1, 106, 'FIVE'), (4, 106, '640'), (6, 106, '30-09-2026'), (11, 106, '34'), (10, 108, 'TRUCK'),
            (8, 109, '08:00:00'),
            (10, 112, 'SEMEN'), (11, 112, '1,250'),
        ), self.EDGES)
        # Same 42-column layout as the Excel reports, which have the captain in column 4.
        self.assertEqual([r[1] for r in rows], ['JUSMA JAYA', 'FIVE', None])
        self.assertEqual([(r[7], r[9]) for r in rows[:2]], [('2026-10-07', '2026-10-13'), ('2026-09-30', '2026-10-14')])
        self.assertEqual([(r[11], r[12]) for r in rows], [(None, None), ('HEAD TRUCK', 34.0), ('SEMEN', 1250.0)])
        self.assertEqual(rows[0][19], 12.0)

    def test_missing_departure_date_is_not_shifted_to_another_vessel(self):
        with self.assertRaises(ValueError):
            simopel_rows_from_boxes(simopel_boxes(
                (0, 100, '1'), (1, 100, 'A'), (4, 100, '21'), (6, 100, '1/10/2026'),
                (0, 106, '2'), (1, 106, 'B'), (4, 106, '22'), (6, 106, '1/10/2026'), (8, 106, '2/10/2026')), self.EDGES)


def simopel_row(**cols):
    """A 42-cell SIMOPEL row with the given cells set."""
    row = [None] * 42
    for col, value in cols.items():
        row[int(col[1:])] = value
    return row


class SimopelVehiclesTest(unittest.TestCase):
    RECS = simopel_records_from_rows([
        # Motorcycles, cars, trucks and UN (cargo carried on board, not a vehicle count), unloaded then loaded.
        simopel_row(c1='BONTOHARU', c22=10, c23=13, c24=2, c25=111, c37=17, c38=5, c39=11, c40=110),
        simopel_row(c1='AWU AWU', c22=1, c38=3),
    ], 'Pelabuhan Pamatata', 2026, 3)

    def test_vehicle_types_are_read_and_un_is_left_out(self):
        r = self.RECS[0]
        self.assertEqual((r['motor_turun'], r['mobil_turun'], r['truk_turun']), (10, 13, 2))
        self.assertEqual((r['motor_naik'], r['mobil_naik'], r['truk_naik']), (17, 5, 11))

    def test_monthly_totals_leave_trucks_empty_where_not_reported(self):
        jampea = {'pelabuhan': 'Pelabuhan Jampea', 'tahun': 2026, 'bulan': 3, 'motor_turun': 4, 'motor_naik': 3,
                  'mobil_turun': 1, 'mobil_naik': 0, 'truk_turun': '', 'truk_naik': ''}
        self.assertEqual(port_vehicles_monthly(self.RECS + [jampea]), [
            {'periode': '2026-03', 'kode_simpul': 'JMP', 'motor': 7, 'mobil': 1, 'truk': None, 'total': 8},
            {'periode': '2026-03', 'kode_simpul': 'PMT', 'motor': 28, 'mobil': 21, 'truk': 13, 'total': 62}])


SIMOPEL_XLSX = sorted(glob.glob(os.path.join(RAW_DIR, 'Benteng/2026/*.xlsx')))


@unittest.skipUnless(SIMOPEL_XLSX, 'raw data not available')
class SimopelVehiclesRealFileTest(unittest.TestCase):
    def test_excel_vehicles_match_report_recap(self):
        for path in SIMOPEL_XLSX:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            for name in wb.sheetnames:
                rows = list(wb[name].iter_rows(values_only=True))
                recap = {r[6]: r[9] for r in rows if len(r) > 9 and r[6] in ('MOTOR', 'MOBIL', 'TRUK')}
                recs = simopel_records_from_rows(rows[11:], simopel_port_name(name), 2026, 1)
                with self.subTest(file=os.path.basename(path), port=name):
                    self.assertEqual({k.upper(): sum(r[f'{k}_turun'] + r[f'{k}_naik'] for r in recs)
                                      for k in ('motor', 'mobil', 'truk')}, recap)


SIMOPEL_OCT_PDF = os.path.join(RAW_DIR, 'Benteng/2026/2026_10_SIMOPEL OKTOBER 2026.pdf')


@unittest.skipUnless(os.path.exists(SIMOPEL_OCT_PDF), 'raw data not available')
class SimopelPdfRealFileTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.recs, cls.totals = simopel_pdf_records(fitz.open(SIMOPEL_OCT_PDF), 2026, 10)

    def port(self, name):
        return [r for r in self.recs if r['pelabuhan'] == name]

    def test_passengers_match_report_totals(self):
        for name, turun, naik in (('Pelabuhan Benteng', 2906, 2456), ('Pelabuhan Pamatata', 8262, 11207)):
            self.assertEqual((sum(r['penumpang_turun'] for r in self.port(name)),
                              sum(r['penumpang_naik'] for r in self.port(name))), (turun, naik))
        self.assertEqual(self.port('Pelabuhan Pattumbukang'), [])

    def test_cargo_matches_report_totals(self):
        benteng = self.port('Pelabuhan Benteng')
        self.assertEqual(sum(r['barang_bongkar_ton'] for r in benteng), 472 + 467 + 2369)
        self.assertEqual(sum(r['barang_muat_ton'] for r in benteng), 467 + 143 + 236 + 3)
        self.assertEqual(simopel_total_diffs(self.recs, self.totals), [])

    def test_vehicles_match_report_totals(self):
        pamatata = self.port('Pelabuhan Pamatata')
        self.assertEqual([sum(r[f] for r in pamatata) for f in ('motor_turun', 'mobil_turun', 'truk_turun')],
                         [1547, 1051, 603])
        self.assertEqual(self.totals['Pelabuhan Pamatata']['truk_naik'], 664)

    def test_cargo_continues_across_page_break(self):
        # The last vessel on page 2 loads LPG and PIPA there, and SEPEDA 1 at the top of page 3.
        rec = next(r for r in self.recs if r['nama_kapal'] == 'TIGA PUTRI BONERATE' and r['tanggal_tiba'] == '2026-10-13')
        self.assertEqual(rec['jenis_barang_muat'][-1], 'SEPEDA')

    def test_dates_are_iso(self):
        for r in self.recs:
            self.assertRegex(r['tanggal_tiba'] + r['tanggal_berangkat'], r'^(2026-\d\d-\d\d){2}$')


class NormalizeKomoditasTest(unittest.TestCase):
    def test_spelling_variants_share_one_name(self):
        for raw in ('B.CAMP', 'B. Camp', 'B CAMPURAN', 'CAMPURAN', 'B.CAMPUR'):
            self.assertEqual(normalize_komoditas(raw), 'BARANG CAMPURAN')
        for raw in ('GC', 'G. C', 'KARGO UMUM', 'GC LANJUTAN'):
            self.assertEqual(normalize_komoditas(raw), 'GENERAL CARGO')
        self.assertEqual(normalize_komoditas('ELPJI KSG'), 'LPG KOSONG')
        self.assertEqual(normalize_komoditas('KEBAU'), 'KERBAU')
        self.assertEqual(normalize_komoditas("JAMBU MENTE'"), 'JAMBU MENTE')

    def test_unknown_names_pass_through_cleaned(self):
        self.assertEqual(normalize_komoditas('  rumput   laut kering '), 'RUMPUT LAUT KERING')
        self.assertEqual(normalize_komoditas(''), 'TIDAK DISEBUT')
        self.assertEqual(normalize_komoditas('0'), 'TIDAK DISEBUT')


class JampeaTotalDiffsTest(unittest.TestCase):
    def test_compares_with_grand_total_within_rounding(self):
        rows = [jampea_row(c0='1', c1='KAPALA', c16='SEMEN', c17='80', c20='IKAN HIDUP', c21='0,5', c30='GC', c31='10'),
                jampea_row(c0='JUMLAH TOTAL', c17='81', c19='0', c21='1', c23='0', c31='10')]
        recs = jampea_records_from_rows(rows, 2025, 5)
        self.assertEqual(jampea_total_diffs(recs, rows), [('barang_bongkar_ton', 80.0, 81.0)])

    def test_vehicles_are_compared(self):
        rows = [jampea_row(c0='1', c1='KAPALA', c26='6', c27='2'),
                jampea_row(c0='JUMLAH TOTAL', c26='5', c27='2')]
        recs = jampea_records_from_rows(rows, 2026, 9)
        self.assertEqual(jampea_total_diffs(recs, rows), [('motor_turun', 6, 5.0)])

    def test_no_grand_total_row(self):
        self.assertIsNone(jampea_total_diffs([], [jampea_row(c0='1', c1='KAPALA')]))


def transcribed_row(**cols):
    """A transcription CSV row (all columns blank) with the given cells set."""
    fields = ['no', 'jenis_kapal', 'nama_kapal', 'bendera', 'gt', 'loa', 'tiba', 'pelabuhan_asal', 'berangkat',
              'pelabuhan_tujuan', 'bongkar', 'penumpang_turun', 'hewan_turun', 'motor_turun', 'mobil_turun',
              'truk_turun', 'muat', 'penumpang_naik', 'hewan_naik', 'motor_naik', 'mobil_naik', 'truk_naik',
              'kendaraan_turun', 'kendaraan_naik']
    row = dict.fromkeys(fields, '')
    row.update({k: str(v) for k, v in cols.items()})
    return row


class TranscribedCargoTest(unittest.TestCase):
    def test_type_quantity_pairs(self):
        self.assertEqual(parse_transcribed_cargo('B.CAMP=3;LPG=2.5'), [('B.CAMP', 3.0), ('LPG', 2.5)])

    def test_blank_cell(self):
        self.assertEqual(parse_transcribed_cargo(''), [])


class TranscribedSimopelTest(unittest.TestCase):
    ROWS = [
        transcribed_row(no=1, jenis_kapal='RO-RO FERRY', nama_kapal='DHARMA KARTIKA III', bendera='ID', gt=2624,
                        loa=71.82, tiba='2026-02-02 07:30', pelabuhan_asal='BAU-BAU', berangkat='2026-02-02 12:15',
                        pelabuhan_tujuan='MAKASSAR', bongkar='SEMEN=20;BBM=5', penumpang_turun=2, hewan_turun=3,
                        motor_turun=1, muat='KOPRA=4', penumpang_naik=21, motor_naik=2, mobil_naik=3, truk_naik=5),
        transcribed_row(no=2, nama_kapal='NEW SELSABIEL', gt=36, tiba='2026-02-01 09:00',
                        berangkat='2026-02-02 09:00', penumpang_turun=7),
        transcribed_row(no='JUMLAH', gt=2660, bongkar=25, penumpang_turun=10, hewan_turun=3, motor_turun=1,
                        mobil_turun=0, truk_turun=0, muat=4, penumpang_naik=21, motor_naik=2, mobil_naik=3, truk_naik=5),
    ]

    def test_vessel_fields(self):
        recs, _ = transcribed_simopel_records(self.ROWS, 'Pelabuhan Benteng', 2026, 2)
        self.assertEqual(len(recs), 2)
        r = recs[0]
        self.assertEqual((r['nama_kapal'], r['tipe_kapal'], r['gt'], r['loa']), ('DHARMA KARTIKA III', 'RO-RO FERRY', 2624.0, 71.82))
        self.assertEqual((r['tanggal_tiba'], r['tanggal_berangkat']), ('2026-02-02', '2026-02-02'))
        self.assertEqual((r['barang_bongkar_ton'], r['jenis_barang_bongkar']), (25.0, ['SEMEN', 'BBM']))
        self.assertEqual((r['barang_muat_ton'], r['jenis_barang_muat']), (4.0, ['KOPRA']))
        self.assertEqual((r['penumpang_turun'], r['penumpang_naik'], r['hewan_turun_ekor']), (2, 21, 3))
        self.assertEqual((r['motor_turun'], r['mobil_turun'], r['truk_naik']), (1, 0, 5))
        self.assertEqual(recs[1]['bendera'], 'ID')

    def test_totals_compared_with_report_row(self):
        _, diffs = transcribed_simopel_records(self.ROWS, 'Pelabuhan Benteng', 2026, 2)
        self.assertEqual(diffs, [('penumpang_turun', 9, 10.0)])

    def test_untyped_vehicle_counts(self):
        # The January 2026 Pattumbukang report counts vehicles without splitting them by type.
        rows = [transcribed_row(no=1, nama_kapal='TAKABONERATE', gt=842, kendaraan_turun=8, kendaraan_naik=15),
                transcribed_row(no='JUMLAH', gt=842, kendaraan_turun=8, kendaraan_naik=15)]
        recs, diffs = transcribed_simopel_records(rows, 'Pelabuhan Pattumbukang', 2026, 1)
        self.assertEqual(diffs, [])
        r = recs[0]
        self.assertEqual((r['motor_turun'], r['mobil_naik'], r['truk_naik']), ('', '', ''))
        self.assertEqual((r['kendaraan_tanpa_jenis_turun'], r['kendaraan_tanpa_jenis_naik']), (8, 15))
        self.assertEqual(port_vehicles_monthly(recs), [])


class FactRekapUntypedVehiclesTest(unittest.TestCase):
    def test_untyped_vehicles_counted_in_monthly_totals(self):
        rec = {'pelabuhan': 'Pelabuhan Pattumbukang', 'tahun': 2026, 'bulan': 1, 'penumpang_turun': 0,
               'penumpang_naik': 0, 'barang_bongkar_ton': 0.0, 'barang_muat_ton': 0.0, 'hewan_turun_ekor': 0,
               'hewan_naik_ekor': 0, 'motor_turun': '', 'mobil_turun': '', 'truk_turun': '', 'motor_naik': '',
               'mobil_naik': '', 'truk_naik': '', 'kendaraan_tanpa_jenis_turun': 8, 'kendaraan_tanpa_jenis_naik': 15}
        # build_fact_rekap also writes its CSV; keep the real output folder untouched.
        with tempfile.TemporaryDirectory() as tmp, mock.patch('build_datasets.OUT_DIR', tmp):
            row = [r for r in build_fact_rekap([], [], [rec]) if r['kode_simpul'] == 'PTB'][0]
        self.assertEqual((row['kendaraan_turun'], row['kendaraan_naik']), (8, 15))


class TranscriptionFilesTest(unittest.TestCase):
    """The committed transcriptions of scanned reports against the totals printed in those reports."""
    # Differences left in on purpose: each is in the report itself (see data_transkripsi/README.md).
    KNOWN_DIFFS = {
        'simopel_2026_01_benteng.csv': [],
        'simopel_2026_01_pattumbukang.csv': [],
        'simopel_2026_02_benteng.csv': [('penumpang_naik', 915, 902.0)],
        'simopel_2026_02_pamatata.csv': [('penumpang_turun', 5779, 5774.0), ('penumpang_naik', 6222, 6219.0)],
        'simopel_2026_02_pattumbukang.csv': [],
        'jampea_2026_04.csv': [('barang_lanjutan_ton', 1595.0, 1594.0), ('motor_turun', 320, 303.0),
                               ('mobil_turun', 57, 52.0), ('motor_naik', 250, 230.0), ('mobil_naik', 57, 43.0)],
    }
    COUNTS = {'simopel_2026_01_benteng.csv': 73, 'simopel_2026_01_pattumbukang.csv': 7,
              'simopel_2026_02_benteng.csv': 67, 'simopel_2026_02_pamatata.csv': 89,
              'simopel_2026_02_pattumbukang.csv': 12, 'jampea_2026_04.csv': 147}

    def test_every_file_matches_its_report_totals(self):
        found = {name: (recs, diffs) for name, recs, diffs in read_transcriptions(TRANSKRIPSI_DIR)}
        self.assertEqual(sorted(found), sorted(self.KNOWN_DIFFS))
        for name, (recs, diffs) in found.items():
            with self.subTest(file=name):
                self.assertEqual(diffs, self.KNOWN_DIFFS[name])
                self.assertEqual(len(recs), self.COUNTS[name])

    def test_period_and_port_from_file_name(self):
        found = {name: recs for name, recs, _ in read_transcriptions(TRANSKRIPSI_DIR)}
        self.assertEqual({(r['pelabuhan'], r['tahun'], r['bulan']) for r in found['simopel_2026_02_pamatata.csv']},
                         {('Pelabuhan Pamatata', 2026, 2)})
        self.assertEqual({(r['pelabuhan'], r['tahun'], r['bulan']) for r in found['jampea_2026_04.csv']},
                         {('Pelabuhan Jampea', 2026, 4)})

if __name__ == '__main__':
    unittest.main()


# January 2024 as exported from the VHTS sheet TPK (Indonesian number format).
VHTS_JAN_2024 = ['2024', 'Januari', '39', '8495', '9335', '516', '336', '329', '22', '954', '12', '662', '8', '639',
                 '8495', '523', '6,157%', '6,81%', '674', '26', '977', '1.003', '1,49', '10,74', '1,87', '', '2,17', '1,48']


class HotelRecordTest(unittest.TestCase):
    def test_indicators_computed_from_base_counts(self):
        r = hotel_record_from_row(VHTS_JAN_2024)
        self.assertEqual((r['tahun'], r['bulan'], r['jumlah_sampel']), (2024, 1, 39))
        self.assertEqual((r['malam_kamar_tersedia'], r['malam_kamar_terpakai']), (8495, 523))
        self.assertEqual((r['tamu_asing'], r['tamu_indonesia'], r['tamu_total']), (12, 662, 674))
        self.assertEqual(r['persen_tamu_asing'], 1.78)
        self.assertEqual((r['malam_tamu_asing'], r['malam_tamu_indonesia'], r['malam_tamu']), (26, 977, 1003))
        self.assertEqual((r['tpk'], r['tptt']), (6.16, 10.74))
        self.assertEqual((r['rlmt_asing'], r['rlmt_indonesia'], r['rlmt_gabungan']), (2.17, 1.48, 1.49))
        self.assertEqual(r['gpr'], 1.92)

    def test_months_not_yet_filled_are_skipped(self):
        empty = ['2026', 'April'] + ['0'] * 14 + ['#DIV/0!', '', '0', '0', '0', '0'] + ['#DIV/0!'] * 3 + ['', '#DIV/0!', '#DIV/0!']
        self.assertIsNone(hotel_record_from_row(empty))
        self.assertIsNone(hotel_record_from_row(['', '', '', 'room_w', 'bed_w']))

    def test_no_foreign_guests_gives_no_average_stay(self):
        row = list(VHTS_JAN_2024)
        row[8] = row[10] = row[12] = '0'
        self.assertIsNone(hotel_record_from_row(row)['rlmt_asing'])

    def test_formula_cells_checked_against_computation(self):
        self.assertEqual(hotel_formula_diffs(hotel_record_from_row(VHTS_JAN_2024), VHTS_JAN_2024), [])
        row = list(VHTS_JAN_2024)
        row[16] = '7,5%'
        self.assertEqual(hotel_formula_diffs(hotel_record_from_row(row), row), [('tpk', 6.16, 7.5)])


class TpkChangeTest(unittest.TestCase):
    def test_change_against_same_month_last_year(self):
        records = add_tpk_change([{'tahun': 2025, 'bulan': 1, 'tpk': 4.3}, {'tahun': 2025, 'bulan': 2, 'tpk': 5.0},
                                  {'tahun': 2026, 'bulan': 1, 'tpk': 3.66}])
        self.assertEqual([r['tpk_perubahan_poin'] for r in records], [None, None, -0.64])


class VhtsRekapTest(unittest.TestCase):
    def write_rekap(self, path, months):
        wb = openpyxl.Workbook()
        wb.active.title = 'Rekap Total Hotel'
        ws = wb.create_sheet('Ringkasan Per Periode')
        ws.append(['RINGKASAN REKAPITULASI VHTS 2026 PER BULAN'])
        ws.append([])
        ws.append(['No', 'Periode Survei', 'Jumlah Hotel\nAktif'])
        ws.append([None] * 8 + ['Asing', 'Indonesia'])
        for i, row in enumerate(months, 1):
            ws.append([i, *row])
        ws.append([None, 'TOTAL TAHUN 2026 (JAN - SEP)'])
        wb.save(path)

    def test_monthly_summary_read_with_year_from_title(self):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, 'Rekap_Data_VHTS_2026.xlsx')
            self.write_rekap(path, [['01 JANUARI', 43, 9762, 13869, 350, 228, 221, 100, 690, 36, 490, 30, 464],
                                    ['10 OKTOBER', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]])
            records = read_vhts_rekap(path)
        self.assertEqual(len(records), 1)
        r = records[0]
        self.assertEqual((r['tahun'], r['bulan'], r['jumlah_sampel'], r['malam_kamar_terpakai']), (2026, 1, 43, 357))
        self.assertEqual((r['tpk'], r['malam_tamu'], r['tamu_total']), (3.66, 822, 526))

    def test_rekap_replaces_and_extends_sheet_months(self):
        sheet = [{'tahun': 2025, 'bulan': 4, 'tpk': 6.0}, {'tahun': 2026, 'bulan': 3, 'tpk': 5.1}]
        rekap = [{'tahun': 2026, 'bulan': 3, 'tpk': 5.2}, {'tahun': 2026, 'bulan': 4, 'tpk': 7.39}]
        records, conflicts = merge_hotel_records(sheet, rekap)
        self.assertEqual([(r['tahun'], r['bulan'], r['tpk']) for r in records], [(2025, 4, 6.0), (2026, 3, 5.2), (2026, 4, 7.39)])
        self.assertEqual(conflicts, [(2026, 3, 'tpk', 5.1, 5.2)])
        self.assertEqual(records[2]['tpk_perubahan_poin'], 1.39)


@unittest.skipUnless(os.path.exists(VHTS_TPK_CSV), 'raw data not available')
class HotelRealFileTest(unittest.TestCase):
    def test_sheet_months_and_formulas(self):
        records, diffs = read_vhts_tpk(VHTS_TPK_CSV)
        self.assertEqual((records[0]['tahun'], records[0]['bulan']), (2024, 1))
        self.assertGreaterEqual(len(records), 27)
        self.assertEqual(diffs, [])
        self.assertEqual(records[12]['tpk_perubahan_poin'], round(records[12]['tpk'] - records[0]['tpk'], 2))

    def test_rekap_agrees_with_sheet_on_shared_months(self):
        import glob
        rekap = [r for f in sorted(glob.glob(VHTS_REKAP_GLOB)) for r in read_vhts_rekap(f)]
        if not rekap:
            self.skipTest('no rekap workbook')
        _, conflicts = merge_hotel_records(read_vhts_tpk(VHTS_TPK_CSV)[0], rekap)
        self.assertEqual(conflicts, [])


class DashboardHtmlTest(unittest.TestCase):
    def test_hotel_mktj_canvas_and_chart_call_present(self):
        with open('index.html', encoding='utf-8') as f:
            content = f.read()
        self.assertIn('id="hotel-mktj"', content)
        self.assertIn("yearOnYearLine('hotel-mktj', 'malam_kamar_terpakai', 'MKTJ'", content)

    def test_hotel_table_has_mktj_column_and_copy_buttons(self):
        with open('index.html', encoding='utf-8') as f:
            content = f.read()
        self.assertIn('<th>MKTJ</th>', content)
        self.assertIn('orDash(r.malam_kamar_terpakai, fmt)', content)
        self.assertIn('id="copy-hotel-table"', content)
        self.assertIn('id="copy-transport-table"', content)
        self.assertIn('function setupCopyTable', content)
        self.assertIn('href="data_bersih/fact_hotel_bulanan.xlsx"', content)
        self.assertIn('Unduh Excel', content)

    def test_hotel_table_has_independent_year_filter(self):
        with open('index.html', encoding='utf-8') as f:
            content = f.read()
        self.assertIn('id="hotel-table-year-seg"', content)
        self.assertIn('hotelTableYear', content)
        self.assertIn('function renderHotelTable', content)



class HotelPubPdfTest(unittest.TestCase):
    def test_solve_hotel_counts_matches_target_ratios(self):
        mktj, mkts, mt, mtts = solve_hotel_counts(231, 2.33, 1.72, 1.74, 3.81)
        self.assertEqual(round(mktj / mkts * 100, 2), 2.33)
        self.assertEqual(round(mt / 231, 2), 1.72)
        self.assertEqual(round(mt / mktj, 2), 1.74)
        self.assertEqual(round(mt / mtts * 100, 2), 3.81)

    def test_pdf_extraction_if_file_exists(self):
        import glob
        pdf_files = glob.glob(VHTS_PUB_2023_GLOB)
        if not pdf_files:
            self.skipTest('2023 hotel publication PDF not available')
        records = read_vhts_pdf_2023(pdf_files[0])
        self.assertEqual(len(records), 12)
        self.assertEqual(records[0]['tahun'], 2023)
        self.assertEqual(records[0]['bulan'], 1)
        self.assertEqual(records[0]['tpk'], 2.33)
        self.assertEqual(records[0]['tamu_total'], 231)
        self.assertEqual(records[4]['bulan'], 5)
        self.assertEqual(records[4]['tamu_total'], 1298)
        self.assertEqual(records[4]['tpk'], 14.32)

    def test_merge_with_extra_records_computes_yoy_change(self):
        pdf_recs = [{'tahun': 2023, 'bulan': 1, 'tpk': 2.33, 'malam_kamar_tersedia': 9785, 'malam_kamar_terpakai': 228}]
        sheet_recs = [{'tahun': 2024, 'bulan': 1, 'tpk': 6.16, 'malam_kamar_tersedia': 8495, 'malam_kamar_terpakai': 523}]
        records, conflicts = merge_hotel_records(sheet_recs, [], extra_records=pdf_recs)
        self.assertEqual(len(records), 2)
        self.assertIsNone(records[0]['tpk_perubahan_poin'])
        self.assertEqual(records[1]['tpk_perubahan_poin'], 3.83)



