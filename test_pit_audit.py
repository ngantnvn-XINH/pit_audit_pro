# -*- coding: utf-8 -*-
"""
Bộ kiểm thử tự động cho phần mềm PIT Audit Pro (pit_audit_pro v1.0).
Toàn bộ dữ liệu kiểm thử là dữ liệu giả lập ẩn danh (CTY A, MST 0100000001...).
"""

from __future__ import annotations

import os
import tempfile
import unittest

import openpyxl

from ledger_payroll_scanner import scan_accounting_ledgers
from npt_tms_engine import audit_dependents, parse_tms_npt_file
from pit_excel_exporter import export_pit_audit_workbook
from pit_tax_rules import (
    calc_housing_taxable_amount,
    calc_progressive_pit_annual,
    calc_progressive_pit_monthly,
    excel_formula_progressive_pit_annual,
    get_policy_for_year,
)
from xml_05qtt_parser import load_pit_declaration


class TestPitAuditPro(unittest.TestCase):
    def test_policy_and_progressive_schedules_across_periods(self) -> None:
        """Kiểm thử chính sách giảm trừ & biểu thuế lũy tiến 7 bậc (<=2025) vs 5 bậc (>=2026)."""
        p19 = get_policy_for_year(2019)
        self.assertEqual((p19.self_deduction_monthly, p19.dependent_deduction_monthly), (9_000_000, 3_600_000))
        p24 = get_policy_for_year(2024)
        self.assertEqual((p24.self_deduction_monthly, p24.dependent_deduction_monthly), (11_000_000, 4_400_000))
        p26 = get_policy_for_year(2026)
        self.assertEqual((p26.self_deduction_monthly, p26.dependent_deduction_monthly), (15_500_000, 6_200_000))

        # Kiểm tra biểu 7 bậc (2024): TNTT 20tr/tháng -> 20tr*20% - 1.65tr = 2.35tr/tháng (28.2tr/năm)
        self.assertEqual(calc_progressive_pit_monthly(20_000_000, year=2024), 2_350_000)
        self.assertEqual(calc_progressive_pit_annual(240_000_000, months=12, year=2024), 28_200_000)

        # Kiểm tra biểu 5 bậc (2026): TNTT 20tr/tháng -> 20tr*10% - 0.5tr = 1.5tr/tháng (18tr/năm)
        self.assertEqual(calc_progressive_pit_monthly(20_000_000, year=2026), 1_500_000)
        self.assertEqual(calc_progressive_pit_annual(240_000_000, months=12, year=2026), 18_000_000)
        # Bậc 5 (2026): TNTT 120tr/tháng -> 120tr*35% - 14.5tr = 27.5tr/tháng
        self.assertEqual(calc_progressive_pit_monthly(120_000_000, year=2026), 27_500_000)

        # Kiểm tra công thức Excel 7 bậc vs 5 bậc
        self.assertIn("60000000", excel_formula_progressive_pit_annual("P2", year=2024))
        self.assertIn("1200000000", excel_formula_progressive_pit_annual("P2", year=2026))
        self.assertNotIn("216000000", excel_formula_progressive_pit_annual("P2", year=2026))

        # Kiểm tra trần tiền thuê nhà 15%
        self.assertEqual(calc_housing_taxable_amount(50_000_000, 200_000_000), 30_000_000)
        self.assertEqual(calc_housing_taxable_amount(20_000_000, 200_000_000), 20_000_000)

    def test_end_to_end_xml_tms_ledger_and_export(self) -> None:
        """Kiểm thử luồng đầy đủ: Đọc XML 05/QTT-TNCN + Đối chiếu NPT TMS + Quét sổ chi phí + Xuất báo cáo 7 sheet."""
        xml_05 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>953</maTKhai><tenTKhai>Tờ khai QTT TNCN</tenTKhai>
        <KyKKhaiThue><kyKKhai>2024</kyKKhai><kyKKhaiTuNgay>01/01/2024</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2024</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2025-03-20</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0100000001</mst><tenNNT>CTY A</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <PLuc>
      <PLuc_05_1_BK_QTT>
        <BCaoCTietCNhan>
          <CTietCNhan>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>079090000001</ct09><ct10>1</ct10>
            <ct11>300000000</ct11><ct15>184800000</ct15><ct17>25200000</ct17><ct19>90000000</ct19><ct20>6000000</ct20>
          </CTietCNhan>
        </BCaoCTietCNhan>
      </PLuc_05_1_BK_QTT>
      <PLuc_05_2_BK_QTT>
        <BCaoCTietCNhan>
          <CTietCNhan>
            <ct07>Trần Văn B</ct07><ct08>8000000002</ct08><ct09>079088000002</ct09><ct10>0</ct10>
            <ct11>30000000</ct11><ct14>3000000</ct14>
          </CTietCNhan>
        </BCaoCTietCNhan>
      </PLuc_05_2_BK_QTT>
      <PLuc_05_3_BK_QTT>
        <BCaoCTietNPT>
          <CTietNPT>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>Nguyễn Bé Một</ct09>
            <ct10>01/01/2018</ct10><ct11>8900000001</ct11><ct12>CCCD</ct12><ct13>079218000001</ct13>
            <ct14>Con</ct14><ct15>01/2024</ct15><ct16>12/2024</ct16>
          </CTietNPT>
        </BCaoCTietNPT>
      </PLuc_05_3_BK_QTT>
    </PLuc>
  </HSoKhaiThue>
</HSoThueDTu>"""

        tms_csv = (
            "19.11.2026 HIỂN THỊ DANH SÁCH ĐỘNG\n\nDanh sách kết quả\n"
            "Ngày tạo,Ngày TĐ,MST NNT,Tên NNT,MST NPT,Tên NPT,Tên trạng thái NPT,Ngày sinh,CMND,Quan hệ,Tháng,Tháng,Mẫu BK/TK,Mã trạng t\n"
            "10.01.2024,10.07.2024,8000000001,Nguyễn Văn A,8900000001,Nguyễn Bé Một,NNT đang hoạt động,01.01.2018,079218000001,Con,12024,62024,16-TH,00\n"
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            xml_p = os.path.join(tmpdir, "05qtt_2024.xml")
            tms_p = os.path.join(tmpdir, "tms_npt.csv")
            led_p = os.path.join(tmpdir, "so_chi_tiet_334_642.xlsx")
            out_p = os.path.join(tmpdir, "BaoCao_KiemTra_TNCN.xlsx")

            with open(xml_p, "w", encoding="utf-8") as f:
                f.write(xml_05)
            with open(tms_p, "w", encoding="utf-8") as f:
                f.write(tms_csv)

            # Tạo file sổ chi tiết tài khoản giả lập (TK 334, 353, 642)
            wb_l = openpyxl.Workbook()
            ws_l = wb_l.active
            ws_l.title = "SoChiTiet"
            ws_l.append(["Ngày CT", "Số CT", "Diễn giải", "TK Nợ", "TK Có", "Phát sinh Nợ", "Phát sinh Có", "Đối tượng"])
            ws_l.append(["31/12/2024", "PC001", "Trả lương nhân viên năm 2024", "3341", "1121", 300_000_000, 0, "Nhân viên"])
            ws_l.append(["31/12/2024", "PK001", "Hạch toán chi phí lương 2024", "3341", "6421", 0, 330_000_000, "Nhân viên"])
            ws_l.append(["15/06/2024", "PC002", "Chi tiền thuê nhà cho chuyên gia nước ngoài", "6427", "1121", 120_000_000, 0, "Chuyên gia X"])
            ws_l.append(["20/08/2024", "PC003", "Chi hoa hồng môi giới cá nhân ngoài HĐLĐ", "6417", "1111", 15_000_000, 0, "Cá nhân Y"])
            ws_l.append(["25/12/2024", "PC004", "Chi thưởng lễ Tết đích danh từ quỹ phúc lợi", "3531", "1111", 20_000_000, 0, "Nhân viên"])
            wb_l.save(led_p)

            decl = load_pit_declaration(xml_p)
            self.assertEqual(decl.year, 2024)
            self.assertEqual(len(decl.rows_051), 1)
            self.assertEqual(len(decl.rows_052), 1)
            self.assertEqual(len(decl.rows_053), 1)

            tms_rows = parse_tms_npt_file(tms_p)
            npt_res, per_nnt = audit_dependents(decl.rows_053, tms_rows)
            self.assertEqual(npt_res[0].valid_months, 6)
            self.assertEqual(npt_res[0].disallowed_months, 6)
            self.assertEqual(per_nnt["8000000001"], (12, 6))

            led_sum = scan_accounting_ledgers([led_p])
            self.assertEqual(led_sum.tk334_debit_total, 300_000_000)
            self.assertEqual(led_sum.tk334_credit_total, 330_000_000)
            self.assertEqual(led_sum.tk353_debit_total, 20_000_000)
            self.assertEqual(len(led_sum.flagged_entries), 3)

            export_pit_audit_workbook(out_p, decl, npt_res, per_nnt, tms_rows, ledger_summary=led_sum)
            wb_out = openpyxl.load_workbook(out_p, data_only=False)
            self.assertEqual(
                wb_out.sheetnames,
                [
                    "TongHop_KiemTra_TNCN",
                    "TinhLai_05_1",
                    "TinhLai_05_2",
                    "DoiChieu_05_3",
                    "DS_NPT_TMS",
                    "DoiChieu_QuyLuong_334",
                    "QuetRuiRo_ChiPhi",
                ],
            )
            # Kiểm tra sheet Biên bản thuần đen-trắng (không tô màu nền ô)
            ws_sum = wb_out["TongHop_KiemTra_TNCN"]
            for rr in range(9, 17):
                for cc in range(1, 6):
                    self.assertIsNone(ws_sum.cell(rr, cc).fill.fill_type)
            # Kiểm tra TinhLai_05_1 liên kết SUMIF tự động từ DoiChieu_05_3
            self.assertIn("SUMIF(DoiChieu_05_3!", str(wb_out["TinhLai_05_1"]["M2"].value))

    def test_v11_multi_year_supplements_filter_and_direct_053_reconciliation(self) -> None:
        """Kiểm thử v1.1: Nạp nhiều năm + tờ khai bổ sung, lọc Từ năm..Đến năm, kế thừa 05-3, xuất QTT_TNCN_YYYY.xlsx chuẩn mẫu & đối chiếu trực tiếp trên 05-3."""
        from pit_workflow import export_yearly_tncn_with_audit
        from tax_parser import parse_tax_xml

        xml_2022 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>953</maTKhai><tenTKhai>Tờ khai QTT TNCN</tenTKhai>
        <KyKKhaiThue><kyKKhai>2022</kyKKhai><kyKKhaiTuNgay>01/01/2022</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2022</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2023-03-20</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0100000001</mst><tenNNT>CTY A</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <CTieuTKhaiChinh><ct21>1</ct21></CTieuTKhaiChinh>
  </HSoKhaiThue>
</HSoThueDTu>"""

        xml_2024_ct = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>953</maTKhai><tenTKhai>Tờ khai QTT TNCN</tenTKhai>
        <KyKKhaiThue><kyKKhai>2024</kyKKhai><kyKKhaiTuNgay>01/01/2024</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2024</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2025-03-20</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0100000001</mst><tenNNT>CTY A</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <CTieuTKhaiChinh><ct21>1</ct21></CTieuTKhaiChinh>
    <PLuc>
      <PLuc_05_3_BK_QTT>
        <BCaoCTietNPT><CTietNPT>
          <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>Nguyễn Bé Một</ct09>
          <ct10>01/01/2018</ct10><ct11>8900000001</ct11><ct12>CCCD</ct12><ct13>079218000001</ct13>
          <ct14>Con</ct14><ct15>01/2024</ct15><ct16>12/2024</ct16>
        </CTietNPT></BCaoCTietNPT>
      </PLuc_05_3_BK_QTT>
    </PLuc>
  </HSoKhaiThue>
</HSoThueDTu>"""

        # Tờ khai bổ sung lần 1 năm 2024 (không đính kèm 05-3 -> phải tự kế thừa 05-3 từ bản chính thức!)
        xml_2024_bs1 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>953</maTKhai><tenTKhai>Tờ khai QTT TNCN</tenTKhai>
        <KyKKhaiThue><kyKKhai>2024</kyKKhai><kyKKhaiTuNgay>01/01/2024</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2024</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2025-05-15</ngayLapTKhai><soLan>1</soLan>
      </TKhaiThue>
      <NNT><mst>0100000001</mst><tenNNT>CTY A</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <CTieuTKhaiChinh><ct21>2</ct21></CTieuTKhaiChinh>
  </HSoKhaiThue>
</HSoThueDTu>"""

        tms_csv = (
            "19.11.2026 HIỂN THỊ DANH SÁCH ĐỘNG\n\nDanh sách kết quả\n"
            "Ngày tạo,Ngày TĐ,MST NNT,Tên NNT,MST NPT,Tên NPT,Tên trạng thái NPT,Ngày sinh,CMND,Quan hệ,Tháng,Tháng,Mẫu BK/TK,Mã trạng t\n"
            "10.01.2024,10.07.2024,8000000001,Nguyễn Văn A,8900000001,Nguyễn Bé Một,NNT đang hoạt động,01.01.2018,079218000001,Con,12024,62024,16-TH,00\n"
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            f22 = os.path.join(tmpdir, "2022.xml")
            f24_0 = os.path.join(tmpdir, "2024_ct.xml")
            f24_1 = os.path.join(tmpdir, "2024_bs1.xml")
            tms_p = os.path.join(tmpdir, "tms.csv")
            out_dir = os.path.join(tmpdir, "out")
            for p, txt in ((f22, xml_2022), (f24_0, xml_2024_ct), (f24_1, xml_2024_bs1), (tms_p, tms_csv)):
                with open(p, "w", encoding="utf-8") as f:
                    f.write(txt)

            decls = [parse_tax_xml(f22), parse_tax_xml(f24_0), parse_tax_xml(f24_1)]
            # Lọc chỉ lấy từ năm 2023 đến 2025 -> chỉ xuất QTT_TNCN_2024.xlsx (bỏ qua 2022)
            created, stats = export_yearly_tncn_with_audit(
                decls, out_dir, year_from=2023, year_to=2025, tms_npt_path=tms_p
            )
            self.assertEqual(len(created), 1)
            self.assertTrue(created[0].endswith("QTT_TNCN_2024.xlsx"))
            self.assertEqual(stats[2024]["total_rows"], 1)
            self.assertEqual(stats[2024]["total_diff_months"], 6)

            wb = openpyxl.load_workbook(created[0], data_only=False)
            # Đúng 4 sheet chuẩn mẫu TK, 05-1, 05-2, 05-3 + DS_NPT_TMS + DoiChieu_NPT
            for s in ("TK", "05-1", "05-2", "05-3", "DS_NPT_TMS", "DoiChieu_NPT"):
                self.assertIn(s, wb.sheetnames)
            # Đối chiếu trực tiếp trên sheet 05-3 (cột L..V, dòng 4)
            ws_053 = wb["05-3"]
            self.assertEqual(ws_053["L4"].value, 12)
            self.assertEqual(ws_053["M4"].value, 6)  # 2024 - 2018 = 6 tuổi
            self.assertIn("Hợp lệ", str(ws_053["N4"].value))
            self.assertEqual(ws_053["O4"].value, "Không trùng")
            self.assertEqual(ws_053["S4"].value, 6)
            self.assertEqual(ws_053["T4"].value, "=MAX(0,L4-S4)")
            self.assertIn("VƯỢT THỜI GIAN ĐĂNG KÝ", str(ws_053["V4"].value))

    def test_v12_dependent_age_and_duplicate_checks(self) -> None:
        """Kiểm thử v1.2: Kiểm tra độ tuổi NPT (con <18 / 18-22 / >22 / trước tháng sinh; cha mẹ trong/ngoài tuổi LĐ) và trùng NPT (cùng NNT, nhiều NNT trên 05-3, trùng trên TMS)."""
        from npt_tms_engine import TmsNptRow, audit_dependents
        from xml_05qtt_parser import Row053
        import datetime

        rows_053 = [
            # 1. Con 20 tuổi (2024 - 2004 = 20t) -> Cảnh báo KT thẻ SV
            Row053(1, "Nguyễn A", "8000000001", "Nguyễn Con Lớn", "15/05/2004", "8900000001", "CCCD", "079204000001", "Con", "01/2024", "12/2024"),
            # 2. Con sinh 08/2024 nhưng khai từ 01/2024 -> KHAI TRƯỚC THÁNG SINH
            Row053(2, "Nguyễn A", "8000000001", "Nguyễn Bé Mới", "10/08/2024", "8900000002", "GKS", "", "Con", "01/2024", "12/2024"),
            # 3. Cha 50 tuổi (sinh 1974) -> TRONG ĐỘ TUỔI LAO ĐỘNG
            Row053(3, "Trần B", "8000000002", "Trần Văn Cha", "01/01/1974", "8900000003", "CCCD", "079074000003", "Cha/Mẹ", "01/2024", "12/2024"),
            # 4. Mẹ 58 tuổi (sinh 1966, tên đệm Thị) -> Nữ ngoài tuổi LĐ 2024 (>= 56.3t) -> Hợp lệ độ tuổi
            Row053(4, "Trần B", "8000000002", "Lê Thị Mẹ", "01/01/1966", "8900000004", "CCCD", "079166000004", "Cha/Mẹ", "01/2024", "12/2024"),
            # 5 & 6. Trùng NPT giữa 2 NNT khác nhau trên 05-3 (vợ & chồng cùng khai 1 con 8900000005)
            Row053(5, "Lê Chồng", "8000000003", "Lê Bé Chung", "01/03/2019", "8900000005", "CCCD", "079219000005", "Con", "01/2024", "12/2024"),
            Row053(6, "Phạm Vợ", "8000000004", "Lê Bé Chung", "01/03/2019", "8900000005", "CCCD", "079219000005", "Con", "06/2024", "12/2024"),
            # 7. Trùng đăng ký với NNT khác trên TMS (8000000099 đang đăng ký 8900000007 trên TMS)
            Row053(7, "Hoàng E", "8000000005", "Hoàng Bé Bảy", "02/02/2020", "8900000007", "CCCD", "079220000007", "Con", "01/2024", "12/2024"),
        ]

        tms_rows = [
            TmsNptRow("01.01.2023", "01.01.2023", "8000000005", "Hoàng E", "8900000007", "Hoàng Bé Bảy", "Đang hoạt động", "00", "02.02.2020", "079220000007", "", "Con", (2023, 1), None, "16-TH", "", datetime.date(2023, 1, 1)),
            TmsNptRow("01.01.2024", "01.01.2024", "8000000099", "NNT Khác", "8900000007", "Hoàng Bé Bảy", "Đang hoạt động", "00", "02.02.2020", "079220000007", "", "Con", (2024, 1), None, "16-TH", "", datetime.date(2024, 1, 1)),
        ]

        res, _ = audit_dependents(rows_053, tms_rows, tax_year=2024)
        # Kiểm tra độ tuổi
        self.assertFalse(res[0].is_age_ok)
        self.assertIn("18–22 tuổi", res[0].age_status)
        self.assertFalse(res[1].is_age_ok)
        self.assertIn("KHAI TRƯỚC THÁNG SINH", res[1].age_status)
        self.assertFalse(res[2].is_age_ok)
        self.assertIn("TRONG ĐỘ TUỔI LAO ĐỘNG", res[2].age_status)
        self.assertTrue(res[3].is_age_ok)
        self.assertIn("Nữ ngoài độ tuổi lao động", res[3].age_status)

        # Kiểm tra trùng NPT trên 05-3 (rows 5 & 6)
        self.assertTrue(res[4].is_dup)
        self.assertIn("TRÙNG NHIỀU NNT TRÊN 05-3", res[4].dup_status)
        self.assertTrue(res[5].is_dup)
        self.assertIn("8000000003", res[5].dup_status)

        # Kiểm tra trùng NPT với NNT khác trên TMS (row 7)
        self.assertTrue(res[6].is_dup)
        self.assertIn("TRÙNG NNT KHÁC TRÊN TMS", res[6].dup_status)
        self.assertIn("8000000099", res[6].dup_status)

    def test_v13_multi_year_ledger_split(self) -> None:
        """Kiểm thử v1.3: Nạp nhiều file sổ chi tiết/bảng lương nhiều năm -> tự động tách đúng dữ liệu từng năm."""
        from ledger_payroll_scanner import scan_accounting_ledgers_by_year

        with tempfile.TemporaryDirectory() as tmpdir:
            f23 = os.path.join(tmpdir, "SoChiTiet_2023.xlsx")
            f24 = os.path.join(tmpdir, "SoChiTiet_2024.xlsx")

            wb23 = openpyxl.Workbook()
            ws23 = wb23.active
            ws23.append(["Ngày CT", "Số CT", "Diễn giải", "TK Nợ", "TK Có", "Phát sinh Nợ", "Phát sinh Có", "Đối tượng"])
            ws23.append(["20/06/2023", "PC23", "Chi tiền thuê nhà chuyên gia", "6427", "1121", 60_000_000, 0, "Chuyên gia A"])
            ws23.append(["31/12/2023", "PL23", "Chi lương nhân viên 2023", "3341", "1121", 200_000_000, 0, "NV"])
            wb23.save(f23)

            wb24 = openpyxl.Workbook()
            ws24 = wb24.active
            ws24.append(["Ngày CT", "Số CT", "Diễn giải", "TK Nợ", "TK Có", "Phát sinh Nợ", "Phát sinh Có", "Đối tượng"])
            ws24.append(["15/09/2024", "PC24", "Chi hoa hồng môi giới cá nhân", "6417", "1111", 12_000_000, 0, "Cá nhân B"])
            ws24.append(["31/12/2024", "PL24", "Chi lương nhân viên 2024", "3341", "1121", 350_000_000, 0, "NV"])
            wb24.save(f24)

            by_yr = scan_accounting_ledgers_by_year([f23, f24])
            self.assertIn(2023, by_yr)
            self.assertIn(2024, by_yr)
            self.assertEqual(by_yr[2023].tk334_debit_total, 200_000_000)
            self.assertEqual(by_yr[2024].tk334_debit_total, 350_000_000)
            self.assertEqual(len(by_yr[2023].flagged_entries), 1)
            self.assertEqual(by_yr[2023].flagged_entries[0].so_ct, "PC23")
            self.assertEqual(len(by_yr[2024].flagged_entries), 1)
            self.assertEqual(by_yr[2024].flagged_entries[0].so_ct, "PC24")

    def test_v13_legacy_xls_html_and_utf16_tsv_reader(self) -> None:
        """Kiểm thử đọc file .xls giả định dạng HTML và UTF-16 TSV kết xuất từ TMS (không bao giờ lỗi 'File is not a zip file')."""
        from npt_tms_engine import parse_tms_npt_file

        with tempfile.TemporaryDirectory() as tmpdir:
            # 1. File TMS dạng UTF-16LE Tab-delimited mang đuôi .xls
            p_utf16 = os.path.join(tmpdir, "tms_sap.xls")
            tsv_txt = (
                "19.11.2026\tHIỂN THỊ DANH SÁCH ĐỘNG\n\nDanh sách kết quả\n"
                "Ngày tạo\tNgày TĐ\tMST NNT\tTên NNT\tMST NPT\tTên NPT\tTên trạng thái NPT\tNgày sinh\tCMND\tQuan hệ\tTháng\tTháng\tMã trạng t\n"
                "01.01.2024\t01.01.2024\t8000000001\tNguyễn Văn A\t8900000001\tNguyễn Bé Một\tNNT đang hoạt động\t01.01.2018\t079218000001\tCon\t12024\t\t00\n"
            )
            with open(p_utf16, "wb") as f:
                f.write(tsv_txt.encode("utf-16"))
            recs1 = parse_tms_npt_file(p_utf16)
            self.assertEqual(len(recs1), 1)
            self.assertEqual(recs1[0].mst_nnt, "8000000001")
            self.assertEqual(recs1[0].tu_thang, (2024, 1))

            # 2. File TMS dạng HTML table mang đuôi .xls
            p_html = os.path.join(tmpdir, "tms_html.xls")
            html_txt = (
                "<html><body><table>"
                "<tr><th>Ngày tạo</th><th>MST NNT</th><th>MST NPT</th><th>Tên NPT</th><th>Tháng</th><th>Tháng</th><th>Mã trạng t</th></tr>"
                "<tr><td>01.02.2024</td><td>8000000002</td><td>8900000002</td><td>Trần Bé Hai</td><td>22024</td><td>62024</td><td>00</td></tr>"
                "</table></body></html>"
            )
            with open(p_html, "w", encoding="utf-8") as f:
                f.write(html_txt)
            recs2 = parse_tms_npt_file(p_html)
            self.assertEqual(len(recs2), 1)
            self.assertEqual(recs2[0].mst_npt, "8900000002")
            self.assertEqual(recs2[0].den_thang, (2024, 6))

    def test_v14_auto_pad_leading_zero_mst_reconciliation(self) -> None:
        """Kiểm thử tự động bù số 0 ở đầu MST khi đối chiếu NPT:
        - Xử lý triệt để trường hợp Excel làm mất số 0 ở đầu MST NNT hoặc MST NPT (9 số thành 10 số).
        - Đối chiếu khớp 100%, không nói người ta sai khi dữ liệu thực tế khớp.
        - Tự động sửa lại định dạng Text @ và bù số 0 trên sheet 05-3."""
        from npt_tms_engine import audit_dependents, parse_tms_npt_file
        from pit_workflow import reconcile_053_inplace
        from xml_05qtt_parser import Row053, clean_mst

        # 1. Kiểm tra hàm clean_mst trên nhiều định dạng
        self.assertEqual(clean_mst("101234567"), "0101234567")
        self.assertEqual(clean_mst(101234567), "0101234567")
        self.assertEqual(clean_mst("101234567.0"), "0101234567")
        self.assertEqual(clean_mst(101234567.0), "0101234567")
        self.assertEqual(clean_mst("0101234567"), "0101234567")
        self.assertEqual(clean_mst("8000000001"), "8000000001")
        self.assertEqual(clean_mst("890000001"), "0890000001")
        self.assertEqual(clean_mst("101234567-001"), "0101234567-001")
        self.assertEqual(clean_mst("101234567-1"), "0101234567-001")
        self.assertEqual(clean_mst("101234567001"), "0101234567001")
        self.assertEqual(clean_mst(None), "")
        self.assertEqual(clean_mst(""), "")
        self.assertEqual(clean_mst("0"), "")

        with tempfile.TemporaryDirectory() as tmpdir:
            # 2. File TMS bị thiếu số 0 ở đầu MST NNT (100000001 thay vì 0100000001) và MST NPT (890000001 thay vì 0890000001)
            tms_p = os.path.join(tmpdir, "tms_npt_missing_zero.csv")
            tms_csv = (
                "19.11.2026 HIỂN THỊ DANH SÁCH ĐỘNG\n\nDanh sách kết quả\n"
                "Ngày tạo,Ngày TĐ,MST NNT,Tên NNT,MST NPT,Tên NPT,Tên trạng thái NPT,Ngày sinh,CMND,Quan hệ,Tháng,Tháng,Mẫu BK/TK,Mã trạng t\n"
                "10.01.2024,10.07.2024,100000001,Nguyễn Văn A,890000001,Nguyễn Bé Một,NNT đang hoạt động,01.01.2018,079218000001,Con,12024,122024,16-TH,00\n"
            )
            with open(tms_p, "w", encoding="utf-8") as f:
                f.write(tms_csv)

            tms_rows = parse_tms_npt_file(tms_p)
            self.assertEqual(len(tms_rows), 1)
            # Tự động bù số 0 khi parse
            self.assertEqual(tms_rows[0].mst_nnt, "0100000001")
            self.assertEqual(tms_rows[0].mst_npt, "0890000001")

            # 3. Danh sách 05-3: Tờ khai đầy đủ 10 số (0100000001 & 0890000001) đối chiếu với TMS ban đầu bị thiếu số 0
            row_053_a = Row053(
                stt=1,
                ho_ten_nnt="Nguyễn Văn A",
                mst_nnt="0100000001",
                ho_ten_npt="Nguyễn Bé Một",
                ngay_sinh="01/01/2018",
                mst_npt="0890000001",
                loai_gt="CCCD",
                so_gt="079218000001",
                quan_he="Con",
                tu_thang="01/2024",
                den_thang="12/2024",
            )
            res_a, per_a = audit_dependents([row_053_a], tms_rows, tax_year=2024)
            self.assertTrue(res_a[0].is_ok, f"Đối chiếu phải KHỚP nhưng bị báo lỗi: {res_a[0].status}")
            self.assertEqual(res_a[0].status, "KHỚP")
            self.assertEqual(res_a[0].valid_months, 12)
            self.assertEqual(res_a[0].disallowed_months, 0)
            self.assertIn("0100000001", per_a)

            # 4. Ngược lại: Bảng kê 05-3 bị thiếu số 0 (hoặc dạng số nguyên) đối chiếu với TMS có đủ số 0
            row_053_b = Row053(
                stt=1,
                ho_ten_nnt="Nguyễn Văn A",
                mst_nnt="100000001",  # Thiếu số 0
                ho_ten_npt="Nguyễn Bé Một",
                ngay_sinh="01/01/2018",
                mst_npt="890000001",   # Thiếu số 0
                loai_gt="CCCD",
                so_gt="079218000001",
                quan_he="Con",
                tu_thang="01/2024",
                den_thang="12/2024",
            )
            res_b, per_b = audit_dependents([row_053_b], tms_rows, tax_year=2024)
            self.assertTrue(res_b[0].is_ok, f"05-3 thiếu số 0 vẫn phải KHỚP: {res_b[0].status}")
            self.assertEqual(res_b[0].status, "KHỚP")
            self.assertEqual(row_053_b.mst_nnt, "0100000001")
            self.assertEqual(row_053_b.mst_npt, "0890000001")

            # 5. Đối chiếu trực tiếp trên workbook Excel (sheet 05-3 chứa số nguyên mất số 0)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "05-3"
            ws.append(["STT", "Họ tên NNT", "MST NNT", "Họ tên NPT", "Ngày sinh", "MST NPT", "Loại GT", "Số GT", "Quan hệ", "Từ tháng", "Đến tháng"])
            ws.append(["1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11"])
            ws.append(["[1]", "[2]", "[3]", "[4]", "[5]", "[6]", "[7]", "[8]", "[9]", "[10]", "[11]"])
            # Dòng 4: MST NNT và MST NPT lưu dạng số (int) mất số 0
            ws.append([1, "Nguyễn Văn A", 100000001, "Nguyễn Bé Một", "01/01/2018", 890000001, "CCCD", "079218000001", "Con", "01/2024", "12/2024"])

            st = reconcile_053_inplace(wb, tms_rows, tax_year=2024)
            self.assertEqual(st["matched"], 1)
            self.assertEqual(st["total_diff_months"], 0)
            # Ô MST trên sheet 05-3 phải được tự động sửa lại đủ 10 số và format Text @
            self.assertEqual(ws.cell(4, 3).value, "0100000001")
            self.assertEqual(ws.cell(4, 3).number_format, "@")
            self.assertEqual(ws.cell(4, 6).value, "0890000001")
            self.assertEqual(ws.cell(4, 6).number_format, "@")
            # Cột V (kết quả đối chiếu tổng hợp) phải là KHỚP
            self.assertEqual(ws.cell(4, 22).value, "KHỚP")

    def test_tms_multi_row_history_merge_and_reversed_dates(self) -> None:
        """
        Kiểm thử hợp nhất lịch sử nhiều dòng trên TMS & xử lý Từ tháng > Đến tháng bị ngược:
        1. Nhiều dòng qua các năm (có dòng trống Đến tháng xen kẽ) kết thúc ở 12/2023 -> hiểu 01/2018..12/2023.
        2. Nhiều dòng qua các năm đều trống Đến tháng, chỉ dòng cuối 01/2023..12/2023 -> hiểu 01/2018..12/2023.
        3. Dòng bị ngược Từ tháng > Đến tháng (01/2025 -> 01/2022) -> tự đảo thành 01/2022..01/2025.
        4. Hai giai đoạn gián đoạn (01/2018..12/2018 và 01/2021..12/2022) -> không tự nối qua 2019-2020.
        """
        import datetime
        from npt_tms_engine import TmsNptRow, audit_dependents
        from xml_05qtt_parser import Row053

        def _mk_tms(mst_nnt: str, mst_npt: str, f, t, sd=(2020, 1, 1)) -> TmsNptRow:
            return TmsNptRow(
                ngay_tao="", ngay_td="", mst_nnt=mst_nnt, ten_nnt="NNT Test",
                mst_npt=mst_npt, ten_npt="NPT Test", trang_thai="Đang hoạt động", ma_tt="00",
                ngay_sinh="01.01.1955", cmnd="111222333", ho_chieu="", quan_he="Cha/Mẹ",
                tu_thang=f, den_thang=t, mau_tk="02TH", gks_so="", sort_date=datetime.date(*sd),
            )

        # Case 1: 01/2018-12/2018, 01/2019-None, 01/2020-12/2020, ..., 01/2023-12/2023
        tms_case1 = [
            _mk_tms("8000000101", "8900000101", (2018, 1), (2018, 12), (2018, 1, 1)),
            _mk_tms("8000000101", "8900000101", (2019, 1), None, (2019, 1, 1)),
            _mk_tms("8000000101", "8900000101", (2020, 1), (2020, 12), (2020, 1, 1)),
            _mk_tms("8000000101", "8900000101", (2021, 1), (2021, 12), (2021, 1, 1)),
            _mk_tms("8000000101", "8900000101", (2022, 1), (2022, 12), (2022, 1, 1)),
            _mk_tms("8000000101", "8900000101", (2023, 1), (2023, 12), (2023, 1, 1)),
        ]
        for yr in (2018, 2019, 2020, 2021, 2022, 2023):
            r053 = Row053(1, "NNT Test", "8000000101", "NPT Test", "01/01/1955", "8900000101", "CMND", "111222333", "Cha/Mẹ", f"01/{yr}", f"12/{yr}")
            res, _ = audit_dependents([r053], tms_case1, tax_year=yr)
            self.assertTrue(res[0].is_ok, f"Year {yr} should be OK, got {res[0].status}")
            self.assertEqual(res[0].tms_from, "01/2018")
            self.assertEqual(res[0].tms_to, "12/2023")
            self.assertEqual(res[0].valid_months, 12)
        # 2024 phải bị cắt (ngoài thời gian đăng ký TMS)
        r053_2024 = Row053(1, "NNT Test", "8000000101", "NPT Test", "01/01/1955", "8900000101", "CMND", "111222333", "Cha/Mẹ", "01/2024", "12/2024")
        res_2024, _ = audit_dependents([r053_2024], tms_case1, tax_year=2024)
        self.assertFalse(res_2024[0].is_ok)
        self.assertEqual(res_2024[0].valid_months, 0)
        self.assertIn("NGOÀI THỜI GIAN ĐĂNG KÝ TMS", res_2024[0].status)

        # Case 2: 01/2018-None .. 01/2022-None, 01/2023-12/2023 -> 01/2018..12/2023
        tms_case2 = [
            _mk_tms("8000000102", "8900000102", (2018, 1), None, (2018, 1, 1)),
            _mk_tms("8000000102", "8900000102", (2019, 1), None, (2019, 1, 1)),
            _mk_tms("8000000102", "8900000102", (2020, 1), None, (2020, 1, 1)),
            _mk_tms("8000000102", "8900000102", (2021, 1), None, (2021, 1, 1)),
            _mk_tms("8000000102", "8900000102", (2022, 1), None, (2022, 1, 1)),
            _mk_tms("8000000102", "8900000102", (2023, 1), (2023, 12), (2023, 1, 1)),
        ]
        r053_c2_2020 = Row053(1, "NNT Test", "8000000102", "NPT Test", "01/01/1955", "8900000102", "CMND", "111222334", "Cha/Mẹ", "01/2020", "12/2020")
        res_c2, _ = audit_dependents([r053_c2_2020], tms_case2, tax_year=2020)
        self.assertTrue(res_c2[0].is_ok)
        self.assertEqual(res_c2[0].tms_from, "01/2018")
        self.assertEqual(res_c2[0].tms_to, "12/2023")
        r053_c2_2024 = Row053(1, "NNT Test", "8000000102", "NPT Test", "01/01/1955", "8900000102", "CMND", "111222334", "Cha/Mẹ", "01/2024", "12/2024")
        res_c2_24, _ = audit_dependents([r053_c2_2024], tms_case2, tax_year=2024)
        self.assertEqual(res_c2_24[0].valid_months, 0)

        # Case 3: Bị ngược Từ tháng > Đến tháng (01/2025 -> 01/2022 => hiểu là 01/2022 -> 01/2025)
        tms_case3 = [_mk_tms("8000000103", "8900000103", (2025, 1), (2022, 1), (2025, 1, 1))]
        r053_c3_2023 = Row053(1, "NNT Test", "8000000103", "NPT Test", "01/01/1955", "8900000103", "CMND", "111222335", "Cha/Mẹ", "01/2023", "12/2023")
        res_c3_23, _ = audit_dependents([r053_c3_2023], tms_case3, tax_year=2023)
        self.assertTrue(res_c3_23[0].is_ok)
        self.assertEqual(res_c3_23[0].tms_from, "01/2022")
        self.assertEqual(res_c3_23[0].tms_to, "01/2025")
        self.assertEqual(res_c3_23[0].valid_months, 12)
        r053_c3_2025 = Row053(1, "NNT Test", "8000000103", "NPT Test", "01/01/1955", "8900000103", "CMND", "111222335", "Cha/Mẹ", "01/2025", "12/2025")
        res_c3_25, _ = audit_dependents([r053_c3_2025], tms_case3, tax_year=2025)
        self.assertEqual(res_c3_25[0].valid_months, 1)
        self.assertEqual(res_c3_25[0].disallowed_months, 11)

        # Case 4 (VD 1): ĐK 01/2023..01/2024 và ĐK 01/2025..(trống) -> tính xuyên suốt từ 01/2023 chưa có thời hạn kết thúc!
        tms_case4 = [
            _mk_tms("8000000104", "8900000104", (2023, 1), (2024, 1), (2023, 1, 1)),
            _mk_tms("8000000104", "8900000104", (2025, 1), None, (2025, 1, 1)),
        ]
        for yr in (2023, 2024, 2025):
            r053_c4 = Row053(1, "NNT Test", "8000000104", "NPT Test", "01/01/1955", "8900000104", "CMND", "111222336", "Cha/Mẹ", f"01/{yr}", f"12/{yr}")
            res_c4, _ = audit_dependents([r053_c4], tms_case4, tax_year=yr)
            self.assertTrue(res_c4[0].is_ok, f"Year {yr} should be OK, got {res_c4[0].status}")
            self.assertEqual(res_c4[0].tms_from, "01/2023")
            self.assertEqual(res_c4[0].tms_to, "Còn hiệu lực")
            self.assertEqual(res_c4[0].valid_months, 12)

        # Case 5 (VD 2): ĐK 01/2022..(trống) và ĐK 01/2023..12/2023 -> tính 01/2022 đến 12/2023 (đã có kỳ kết thúc 12/2023)
        tms_case5 = [
            _mk_tms("8000000105", "8900000105", (2022, 1), None, (2022, 1, 1)),
            _mk_tms("8000000105", "8900000105", (2023, 1), (2023, 12), (2023, 1, 1)),
        ]
        for yr in (2022, 2023):
            r053_c5 = Row053(1, "NNT Test", "8000000105", "NPT Test", "01/01/1955", "8900000105", "CMND", "111222337", "Cha/Mẹ", f"01/{yr}", f"12/{yr}")
            res_c5, _ = audit_dependents([r053_c5], tms_case5, tax_year=yr)
            self.assertTrue(res_c5[0].is_ok)
            self.assertEqual(res_c5[0].tms_from, "01/2022")
            self.assertEqual(res_c5[0].tms_to, "12/2023")
            self.assertEqual(res_c5[0].valid_months, 12)
        r053_c5_24 = Row053(1, "NNT Test", "8000000105", "NPT Test", "01/01/1955", "8900000105", "CMND", "111222337", "Cha/Mẹ", "01/2024", "12/2024")
        res_c5_24, _ = audit_dependents([r053_c5_24], tms_case5, tax_year=2024)
        self.assertEqual(res_c5_24[0].valid_months, 0)

    def test_quick_test_formulas_on_051_and_052(self) -> None:
        """Kiểm thử gắn công thức Số kê khai • Số kiểm tra (sau loại trừ NPT) • Số thuế tính thiếu trên 05-1 (X..AD) và 05-2 (M..Q)."""
        from pit_workflow import add_quick_test_formulas_051_052

        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "05-1"
        # Dòng 4: Cá nhân Ủy quyền -> Số kê khai lấy T4
        ws1.cell(4, 1, 1)
        ws1.cell(4, 2, "Nguyễn Văn A")
        ws1.cell(4, 3, "8000000001")
        ws1.cell(4, 6, "[x]")
        ws1.cell(4, 8, 250_000_000)   # Tổng TNCT (H)
        ws1.cell(4, 12, 1)            # Số NPT (L)
        ws1.cell(4, 13, 184_800_000)  # GTGC (M)
        ws1.cell(4, 15, 20_000_000)   # BH (O)
        ws1.cell(4, 17, 45_200_000)   # TNTT (Q)
        ws1.cell(4, 18, 2_000_000)    # Đã KT (R)
        ws1.cell(4, 20, 2_260_000)    # Phải nộp (T)
        # Dòng 5: Cá nhân Không ủy quyền -> Số kê khai lấy R5
        ws1.cell(5, 1, 2)
        ws1.cell(5, 2, "Lê Thị KUQ")
        ws1.cell(5, 3, "8000000099")
        ws1.cell(5, 6, "[]")
        ws1.cell(5, 8, 220_000_000)
        ws1.cell(5, 13, 132_000_000)
        ws1.cell(5, 18, 3_500_000)    # Đã KT (R)
        ws1.cell(5, 20, 0)            # Phải nộp (T = 0 vì không UQ)
        ws1.cell(6, 1, "TỔNG CỘNG")

        # Sheet 05-3 giả lập đã chạy đối chiếu (có cột U = [DC10] Tiền giảm trừ loại trừ)
        ws3 = wb.create_sheet("05-3")
        ws3.cell(3, 21, "[DC10]")
        ws3.cell(4, 2, "Nguyễn Văn A")
        ws3.cell(4, 3, "8000000001")
        ws3.cell(4, 4, "Nguyễn Bé Con")
        ws3.cell(4, 21, 26_400_000)   # Loại trừ 6 tháng NPT

        ws2 = wb.create_sheet("05-2")
        ws2.cell(4, 1, 1)
        ws2.cell(4, 2, "Trần CTV B")
        ws2.cell(4, 3, "")            # Chưa có MST -> không đủ đk Cam kết 08
        ws2.cell(4, 6, "[]")          # Cư trú 10%
        ws2.cell(4, 7, 15_000_000)    # Tổng TNCT (G)
        ws2.cell(4, 11, 0)            # Đã KT = 0 (K)
        ws2.cell(5, 1, "TỔNG CỘNG")

        cnt = add_quick_test_formulas_051_052(wb, tax_year=2024)
        self.assertEqual(cnt["rows_051"], 2)
        self.assertEqual(cnt["rows_052"], 1)
        # 05-1: X4 (SUMIF loại trừ NPT từ 05-3), Y4 (TNTT sau loại trừ NPT), Z4 (Số kê khai: UQ->T, K.UQ->R), AA4 (Số kiểm tra 7 bậc), AB4 (Số thuế tính thiếu)
        self.assertIn("SUMIF('05-3'!$C$4:$C$4", str(ws1["X4"].value))
        self.assertIn("MAX(132000000,M4-X4)+(L4-1)", str(ws1["Y4"].value))
        self.assertIn(",T4,R4)", str(ws1["Z4"].value))
        self.assertIn(",T5,R5)", str(ws1["Z5"].value))
        self.assertIn("60000000", str(ws1["AA4"].value))
        self.assertEqual(ws1["AB4"].value, "=MAX(0,AA4-Z4)")
        self.assertEqual(ws1["AB6"].value, "=SUM(AB4:AB5)")
        # 05-2: M4 (10%/20%), N4 (Số kê khai = K4), O4 (Số kiểm tra), P4 (Số thuế tính thiếu), Q4 (Cảnh báo)
        self.assertEqual(ws2["N4"].value, "=K4")
        self.assertEqual(ws2["O4"].value, "=IF(AND(M4=0.1,G4<2000000),0,ROUND(MAX(0,G4-I4-J4)*M4,0))")
        self.assertEqual(ws2["P4"].value, "=MAX(0,O4-N4)")
        self.assertIn("CHƯA CÓ MST", str(ws2["Q4"].value))
        self.assertEqual(ws2["P5"].value, "=SUM(P4:P4)")

        # Kiểm tra năm 2026 tự động chuyển sang biểu 5 bậc & GTBT 186tr
        add_quick_test_formulas_051_052(wb, tax_year=2026)
        self.assertIn("120000000", str(ws1["AA4"].value))
        self.assertIn("186000000", str(ws1["AC4"].value))

    def test_v14_extra_tms_folder_checks_multi_income_hkd_and_npt_income(self) -> None:
        """Kiểm thử v1.4: Nạp thư mục Thu nhập nhiều nơi, Danh bạ NPT (HKD), DS NPT có thu nhập -> cảnh báo trực tiếp trên 05-1, 05-2, 05-3."""
        from pit_workflow import apply_extra_tms_checks
        from tms_extra_engine import (
            parse_multi_income_files,
            parse_npt_directory_files,
            parse_npt_income_files,
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            d_mi = os.path.join(tmpdir, "tn_nhieu_noi")
            d_dir = os.path.join(tmpdir, "danh_ba_npt")
            d_inc = os.path.join(tmpdir, "npt_co_tn")
            os.makedirs(d_mi)
            os.makedirs(d_dir)
            os.makedirs(d_inc)

            # 1. File Thu nhập nhiều nơi (Excel)
            wb_mi = openpyxl.Workbook()
            ws_mi = wb_mi.active
            ws_mi.append(["STT", "MST cá nhân", "Họ và tên", "MST tổ chức chi trả", "Tên tổ chức", "Bảng kê", "Năm", "Tổng TNCT", "Thuế đã khấu trừ"])
            ws_mi.append([1, "8000000001", "Nguyễn Văn A", "0109999999", "CTY Khác 1", "05-1", 2024, 150_000_000, 5_000_000])
            ws_mi.append([2, "8000000002", "Trần CTV B", "0108888888", "CTY Khác 2", "05-2", 2024, 30_000_000, 3_000_000])
            wb_mi.save(os.path.join(d_mi, "TN_NhieuNoi_2024.xlsx"))

            # 2. File Danh bạ NPT (HKD đang hoạt động)
            wb_dir = openpyxl.Workbook()
            ws_dir = wb_dir.active
            ws_dir.append(["STT", "MST NPT", "Họ tên NPT", "Loại NNT", "Trạng thái", "Ngày cấp"])
            ws_dir.append([1, "8900000011", "Lê Văn HKD", "Hộ kinh doanh", "Đang hoạt động", "01/01/2020"])
            wb_dir.save(os.path.join(d_dir, "DanhBa_NPT.xlsx"))

            # 3. File DS NPT có thu nhập (> 12tr/năm 2024)
            wb_inc = openpyxl.Workbook()
            ws_inc = wb_inc.active
            ws_inc.append(["STT", "MST NPT", "Họ tên NPT", "Năm", "Tổng thu nhập"])
            ws_inc.append([1, "8900000012", "Phạm Thị Thu Nhập", 2024, 48_000_000])
            wb_inc.save(os.path.join(d_inc, "DS_NPT_CoTN_2024.xlsx"))

            mi_recs = parse_multi_income_files([d_mi])
            dir_recs = parse_npt_directory_files([d_dir])
            inc_recs = parse_npt_income_files([d_inc])
            self.assertEqual(len(mi_recs), 2)
            self.assertEqual(len(dir_recs), 1)
            self.assertEqual(len(inc_recs), 1)

            # Workbook QTT mẫu có 05-1, 05-2, 05-3
            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "05-1"
            ws1.cell(4, 1, 1)
            ws1.cell(4, 2, "Nguyễn Văn A")
            ws1.cell(4, 3, "8000000001")
            ws1.cell(4, 6, "[x]")  # Có ủy quyền QT -> phải bị cảnh báo!

            ws2 = wb.create_sheet("05-2")
            ws2.cell(4, 1, 1)
            ws2.cell(4, 2, "Trần CTV B")
            ws2.cell(4, 3, "8000000002")
            ws2.cell(4, 6, "[]")
            ws2.cell(4, 7, 10_000_000)
            ws2.cell(4, 11, 0)  # Chưa khấu trừ 10% nhưng có TN nơi khác -> phải bị cảnh báo!

            ws3 = wb.create_sheet("05-3")
            ws3.cell(4, 1, 1)
            ws3.cell(4, 2, "NNT 1")
            ws3.cell(4, 4, "Lê Văn HKD")
            ws3.cell(4, 6, "8900000011")
            ws3.cell(4, 10, "01/2024")
            ws3.cell(4, 11, "12/2024")

            ws3.cell(5, 1, 2)
            ws3.cell(5, 2, "NNT 2")
            ws3.cell(5, 4, "Phạm Thị Thu Nhập")
            ws3.cell(5, 6, "8900000012")
            ws3.cell(5, 10, "01/2024")
            ws3.cell(5, 11, "12/2024")

            st = apply_extra_tms_checks(
                wb,
                tax_year=2024,
                company_mst="0100000001",
                multi_income_records=mi_recs,
                npt_dir_records=dir_recs,
                npt_income_records=inc_recs,
            )
            self.assertEqual(st["uq_warnings_051"], 1)
            self.assertEqual(st["kt10_warnings_052"], 1)
            self.assertEqual(st["hkd_warnings_053"], 1)
            self.assertEqual(st["npt_inc_warnings_053"], 1)
            self.assertIn("KHÔNG ĐỦ ĐK UQ", str(ws1["AF4"].value))
            self.assertIn("PHẢI KHẤU TRỪ 10%", str(ws2["S4"].value))
            self.assertIn("HỘ KINH DOANH", str(ws3["W4"].value))
            self.assertIn("KHÔNG ĐỦ ĐK GIẢM TRỪ", str(ws3["X5"].value))

    def test_v15_multi_income_multisheet_two_row_header_and_unwithheld_2021(self) -> None:
        """
        Khóa cứng chống lỗi báo nhầm '1 nguồn thu nhập' khi:
        - File TMS Thu nhập nhiều nơi có nhiều sheet (VD: 2020 ở sheet 1, 2021 ở sheet 2)
        - Tiêu đề gộp 2 tầng + tên cột 'Mã số thuế người nộp thuế' / 'MST CQCT'
        - Tên file có ngày xuất 20260315 (không được bắt nhầm thành năm 2026!)
        - Cá nhân ủy quyền có TN nơi khác (kể cả < 2tr như 1.5tr) chưa khấu trừ đủ 10% -> PHẢI báo KHÔNG ĐỦ ĐK UQ!
        """
        from pit_workflow import apply_extra_tms_checks
        from tms_extra_engine import parse_multi_income_files

        with tempfile.TemporaryDirectory() as tmpdir:
            mi_path = os.path.join(tmpdir, "ThuNhapNhieuNoi_Xuat_20260315.xlsx")
            wb_mi = openpyxl.Workbook()
            ws20 = wb_mi.active
            ws20.title = "2020"
            ws20.append(["MST người nộp thuế", "Họ và tên", "MST CQCT", "Tổng TNCT", "Thuế đã khấu trừ"])
            ws20.append(["8000000099", "Người Năm 2020", "0109999999", 50_000_000, 0])

            # Sheet thứ 2 mới là năm 2021, tiêu đề gộp 2 tầng + dòng đánh số cột (1)(2)...
            # Lưu ý cột thu nhập cố tình đặt tên 'Tổng thu nhập chịu thuế TNCN' (chứa chữ 'thuế TNCN') để khóa lỗi cướp cột!
            ws21 = wb_mi.create_sheet("2021")
            ws21.append(["DANH SÁCH THU NHẬP NHIỀU NƠI - KỲ TÍNH THUẾ NĂM 2021"])
            ws21.append(["STT", "Thông tin cá nhân", "", "", "Tổ chức chi trả", "", "Thu nhập", ""])
            ws21.append(["", "Mã số thuế người nộp thuế", "Họ và tên", "CCCD", "MST CQCT", "Tên CQCT", "Tổng thu nhập chịu thuế TNCN", "Thuế TNCN đã khấu trừ"])
            ws21.append(["(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)", "(8)"])
            # 1. Chính công ty đang kiểm tra (phải loại trừ)
            ws21.append([1, "8000000011", "Nguyễn Văn Một", "001090000011", "0100000001", "Cty Đang Kiểm Tra", 200_000_000, 5_000_000])
            # 2. Nơi khác có TN 1.500.000đ (< 2tr) CHƯA khấu trừ 10% -> KHÔNG ĐỦ ĐK UQ!
            ws21.append([2, "8000000011", "Nguyễn Văn Một", "001090000011", "0108888888", "Cty Khác A", 1_500_000, 0])
            # 3. Người thứ 2 có TN nơi khác 25.000.000đ CHƯA khấu trừ 10% (MST bị mất số 0 đầu trên Excel!)
            ws21.append([3, "100000012", "Trần Thị Hai", "001090000012", "0107777777", "Cty Khác B", 25_000_000, 0])
            wb_mi.save(mi_path)

            recs = parse_multi_income_files([mi_path])
            recs_2021 = [r for r in recs if r.year == 2021]
            self.assertEqual(len(recs_2021), 3)

            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "05-1"
            ws1.cell(4, 1, 1)
            ws1.cell(4, 2, "Nguyễn Văn Một")
            ws1.cell(4, 3, "8000000011")
            ws1.cell(4, 5, "001090000011")
            ws1.cell(4, 6, "[X]")
            ws1.cell(4, 8, 200_000_000)

            ws1.cell(5, 1, 2)
            ws1.cell(5, 2, "Trần Thị Hai")
            ws1.cell(5, 3, "0100000012")
            ws1.cell(5, 5, "001090000012")
            ws1.cell(5, 6, "[X]")
            ws1.cell(5, 8, 120_000_000)

            st = apply_extra_tms_checks(
                wb,
                tax_year=2021,
                company_mst="0100000001",
                multi_income_records=recs,
                multi_income_requested=True,
            )
            self.assertEqual(st["uq_warnings_051"], 2)
            self.assertIn("KHÔNG ĐỦ ĐK UQ", str(ws1["AF4"].value))
            self.assertIn("KHÔNG ĐỦ ĐK UQ", str(ws1["AF5"].value))
            self.assertEqual(ws1["AE4"].value, 1_500_000)
            self.assertEqual(ws1["AE5"].value, 25_000_000)

    def test_v16_exact_43_col_tms_multi_income_layout(self) -> None:
        """
        Khóa cứng mẫu kết xuất chuẩn 43 cột Thu nhập nhiều nơi của TMS (Tổng cục Thuế):
        - Không bị cột 'CQT phát sinh thu nhập' (VD: 39512) cướp làm TNCT
        - Bắt đúng 'MST CQ chi trả' (loại trừ chính công ty đang kiểm tra)
        - Bắt đúng 'Nguồn dữ liệu' (05-1 / 05-2 / bỏ qua 02/QTT-TNCN)
        - Bắt đúng 'Tổng Thu nhập chịu thuế' & 'Tổng số thuế TNCN đã khấu trừ' (kể cả khi có 2 cột trùng tên)
        """
        from pit_workflow import apply_extra_tms_checks
        from tms_extra_engine import parse_multi_income_files

        headers_43 = [
            "CQT quản lý MST cá nhân", "MST cá nhân", "Tên cá nhân", "Nguồn dữ liệu",
            "CQT phát sinh thu nhập", "Tên CQT phát sinh thu nhập", "MST CQ chi trả", "Tên MST CQ chi trả",
            "CQT quản lý của MST CQ chi trả", "Tên CQT quản lý của MST CQ chi trả",
            "Phòng ban quản lý MST CQ chi trả", "Cán bộ quản lý MST Cơ quan chi trả",
            "Trạng thái MST Cơ quan chi trả", "Ngày nộp tờ khai cuối cùng", "Thời gian nộp tờ khai cuối cùng",
            "CQT hướng dẫn quyết toán", "Tên CQT hướng dẫn quyết toán", "Đã nộp 02/QTT-TNCN cùng kỳ",
            "Mã CQT NNT tự quyết toán", "Tên CQT NNT tự quyết toán", "Cá nhân uỷ quyền quyết toán thay",
            "Tổng Thu nhập chịu thuế", "Tổng số thuế TNCN đã khấu trừ",
            "TNCT tại TC trước khi điều chuyển", "TNCT được miễn theo Hiệp định",
            "TNCT được miễn theo qđ của Hợp đồng dầu", "Tổng số tiền giảm trừ gia cảnh",
            "Từ thiện, nhân đạo, khuyến học", "Bảo hiểm được trừ", "Quĩ hưu trí tự nguyện được trừ",
            "Tổng số thuế TNCN đã khấu trừ", "Thuế đã khấu trừ trước khi điều chuyển",
            "Số thuế đã nộp thừa", "Số thuế còn phải nộp",
            "TNCT trong kỳ [20]", "Khoản giảm trừ [25]", "Tổng thu nhập tính thuế [31]",
            "TNCN phát sinh toàn quốc [32]", "Thuế TN, KT, ĐN [33]", "Số thuế còn PN [42]",
            "Số thuế được miễn 0<[42]", "Thuế nộp thừa [44]", "Số CCCD",
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            fp = os.path.join(tmpdir, "TNNN_2021.xlsx")
            wb_mi = openpyxl.Workbook()
            ws = wb_mi.active
            ws.title = "2021"
            ws.append(headers_43)

            # Dòng 1: Chính công ty đang kiểm tra (0100000001) -> PHẢI loại trừ!
            row_self = [""] * 43
            row_self[1] = "8000000055"
            row_self[2] = "Nguyễn Văn Mẫu"
            row_self[3] = "05-1/BK-QTT-TNCN"
            row_self[4] = 10101
            row_self[6] = "0100000001"
            row_self[7] = "Cty Đang Kiểm Tra"
            row_self[21] = 107_000_000
            row_self[22] = 3_160_000
            row_self[42] = "001090000055"
            ws.append(row_self)

            # Dòng 2: Nơi khác (0109999999) có TN 28.900.000 đ nhưng chỉ KT 55.000 đ (< 10%) -> PHẢI BÁO ĐỎ!
            row_other = [""] * 43
            row_other[1] = "8000000055"
            row_other[2] = "Nguyễn Văn Mẫu"
            row_other[3] = "05-2/BK-QTT-TNCN"
            row_other[4] = 39512  # Cột CQT phát sinh thu nhập — TUYỆT ĐỐI không được nhầm thành TNCT!
            row_other[6] = "0109999999"
            row_other[7] = "Cty Khác X"
            row_other[21] = 28_900_000
            row_other[22] = 55_000
            row_other[42] = "001090000055"
            ws.append(row_other)

            wb_mi.save(fp)

            recs = parse_multi_income_files([fp])
            self.assertEqual(len(recs), 2)

            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "05-1"
            ws1.cell(4, 1, 1)
            ws1.cell(4, 2, "Nguyễn Văn Mẫu")
            ws1.cell(4, 3, "8000000055")
            ws1.cell(4, 5, "001090000055")
            ws1.cell(4, 6, "[x]")
            ws1.cell(4, 8, 107_000_000)

            st = apply_extra_tms_checks(
                wb,
                tax_year=2021,
                company_mst="0100000001",
                multi_income_records=recs,
                multi_income_requested=True,
            )
            self.assertEqual(st["uq_warnings_051"], 1)
            self.assertEqual(ws1["AE4"].value, 28_900_000)
            self.assertIn("KHÔNG ĐỦ ĐK UQ", str(ws1["AF4"].value))
            self.assertIn("55,000", str(ws1["AF4"].value))

    def test_v17_two_digit_year_filenames_tnnn_21_tnnn_22_strict_isolation(self) -> None:
        """
        Khóa cứng nhận diện năm viết tắt 2 chữ số ('TNNN 21.xlsx', 'TNNN 22.xlsx', 'NPT 21.xlsx')
        trong cùng 1 folder -> Năm nào chỉ so sánh ĐÚNG với năm đó, TUYỆT ĐỐI không cộng gộp các năm!
        """
        from pit_workflow import apply_extra_tms_checks
        from tms_extra_engine import parse_multi_income_files

        with tempfile.TemporaryDirectory() as tmpdir:
            # Tạo 2 file 'TNNN 21.xlsx' và 'TNNN 22.xlsx' trong cùng 1 folder, sheet mặc định 'Sheet1' (không có cột năm)
            for fn, tn_val, kt_val in (("TNNN 21.xlsx", 28_000_000, 50_000), ("TNNN 22.xlsx", 90_000_000, 9_000_000)):
                wb_f = openpyxl.Workbook()
                ws_f = wb_f.active
                ws_f.title = "Sheet1"
                ws_f.append(["MST cá nhân", "Tên cá nhân", "Nguồn dữ liệu", "MST CQ chi trả", "Tổng Thu nhập chịu thuế", "Tổng số thuế TNCN đã khấu trừ"])
                ws_f.append(["8000000077", "Lê Văn Tách Năm", "05-2", "0109999999", tn_val, kt_val])
                wb_f.save(os.path.join(tmpdir, fn))

            recs = parse_multi_income_files([tmpdir])
            self.assertEqual(len(recs), 2)
            yrs = sorted(r.year for r in recs)
            self.assertEqual(yrs, [2021, 2022])

            # Kiểm tra riêng năm 2021 -> chỉ lấy đúng 28,000,000 (chưa KT đủ 10% -> KHÔNG ĐỦ ĐK UQ!), KHÔNG cộng 90tr của 2022!
            wb21 = openpyxl.Workbook()
            ws21 = wb21.active
            ws21.title = "05-1"
            ws21.cell(4, 1, 1)
            ws21.cell(4, 2, "Lê Văn Tách Năm")
            ws21.cell(4, 3, "8000000077")
            ws21.cell(4, 6, "[x]")
            ws21.cell(4, 8, 110_000_000)
            st21 = apply_extra_tms_checks(wb21, tax_year=2021, company_mst="0100000001", multi_income_records=recs, multi_income_requested=True)
            self.assertEqual(st21["uq_warnings_051"], 1)
            self.assertEqual(ws21["AE4"].value, 28_000_000)
            self.assertIn("KHÔNG ĐỦ ĐK UQ", str(ws21["AF4"].value))

            # Kiểm tra riêng năm 2022 -> chỉ lấy đúng 90,000,000 (đã KT đủ 9,000,000 = 10% -> Đủ ĐK UQ!)
            wb22 = openpyxl.Workbook()
            ws22 = wb22.active
            ws22.title = "05-1"
            ws22.cell(4, 1, 1)
            ws22.cell(4, 2, "Lê Văn Tách Năm")
            ws22.cell(4, 3, "8000000077")
            ws22.cell(4, 6, "[x]")
            ws22.cell(4, 8, 150_000_000)
            st22 = apply_extra_tms_checks(wb22, tax_year=2022, company_mst="0100000001", multi_income_records=recs, multi_income_requested=True)
            self.assertEqual(st22["uq_warnings_051"], 0)
            self.assertEqual(ws22["AE4"].value, 90_000_000)
            self.assertIn("Đủ ĐK UQ", str(ws22["AF4"].value))

    def test_v18_uq_eligible_when_total_tnct_below_108m_132m_186m(self) -> None:
        """
        Khóa cứng quy tắc: Cá nhân UQ có TN nơi khác < 120tr chưa KT 10%, nhưng tổng TNCT các nơi
        < 108tr (trước 2020), < 132tr (2020-2025), < 186tr (từ 2026) -> VẪN ĐỦ ĐK ỦY QUYỀN!
        """
        from pit_workflow import apply_extra_tms_checks
        from tms_extra_engine import MultiIncomeRecord

        cases = [
            # (year, here_tn, other_tn, bk, expect_err)
            (2019, 80_000_000, 20_000_000, "05-2", False),   # Tổng 100tr < 108tr -> Đủ ĐK UQ
            (2019, 90_000_000, 20_000_000, "05-2", True),    # Tổng 110tr >= 108tr -> KHÔNG ĐỦ ĐK UQ
            (2021, 95_000_000, 30_000_000, "05-1", False),   # Kể cả nơi kia khai 05-1 nhưng tổng 125tr < 132tr -> VẪN Đủ ĐK UQ!
            (2021, 107_000_000, 28_000_000, "05-2", True),   # Tổng 135tr >= 132tr -> KHÔNG ĐỦ ĐK UQ
            (2026, 150_000_000, 30_000_000, "05-1", False),  # Tổng 180tr < 186tr -> Đủ ĐK UQ
            (2026, 160_000_000, 30_000_000, "05-2", True),   # Tổng 190tr >= 186tr -> KHÔNG ĐỦ ĐK UQ
        ]
        for yr, here_tn, other_tn, bk, expect_err in cases:
            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "05-1"
            ws1.cell(4, 1, 1)
            ws1.cell(4, 2, "Cá Nhân Kiểm Thử")
            ws1.cell(4, 3, "8000000088")
            ws1.cell(4, 6, "[x]")
            ws1.cell(4, 8, here_tn)

            mi = [
                # Kèm cả dòng của chính công ty (0100000001) để test tự suy luận company_mst khi truyền company_mst=""
                MultiIncomeRecord(
                    mst_nnt="8000000088", cccd="", ho_ten="Cá Nhân Kiểm Thử",
                    mst_tcct="0100000001", ten_tcct="Cty Chính", loai_bk="05-1",
                    year=yr, tnct=here_tn, thue_kt=0.0, source_file="test",
                ),
                MultiIncomeRecord(
                    mst_nnt="8000000088", cccd="", ho_ten="Cá Nhân Kiểm Thử",
                    mst_tcct="0109999999", ten_tcct="Cty Khác", loai_bk=bk,
                    year=yr, tnct=other_tn, thue_kt=0.0, source_file="test",
                ),
            ]
            st = apply_extra_tms_checks(wb, tax_year=yr, company_mst="", multi_income_records=mi, multi_income_requested=True)
            if expect_err:
                self.assertEqual(st["uq_warnings_051"], 1, f"Failed year={yr}")
                self.assertIn("KHÔNG ĐỦ ĐK UQ", str(ws1["AF4"].value))
            else:
                self.assertEqual(st["uq_warnings_051"], 0, f"Failed year={yr}")
                self.assertIn("Đủ ĐK UQ", str(ws1["AF4"].value))

    def test_v19_2016_no_amount_multi_income_and_blank_mst_npt_disallowed(self) -> None:
        """
        Khóa cứng 2 quy tắc sống còn chống sai lệch số liệu khi làm việc với doanh nghiệp:
        1. Bảng Thu nhập nhiều nơi KHÔNG có cột số tiền (VD: TNNN 2016 chỉ có STT, MST, Họ tên, CQ chi trả, Số nơi,
           kể cả có dòng tiêu đề báo cáo 'DANH SÁCH CÁ NHÂN CÓ TỔNG THU NHẬP CHỊU THUẾ NHIỀU NƠI NĂM 2016' ở A1,
           và nằm chung thư mục với file TNNN 2024 có số tiền):
           -> TUYỆT ĐỐI không bịa số tiền (không nhặt nhầm cột STT/Số nơi, không rò số tiền năm 2024 sang năm 2016 kể cả khi chạy trên Excel đã xuất sẵn!),
           -> Để trống hoàn toàn ô tiền AE (05-1) & R (05-2), ghi rõ 'Bảng TMS năm 2016 không có số tiền'.
        2. Người phụ thuộc trên 05-3 KHÔNG CÓ MÃ SỐ THUẾ (trống / 'Chưa có' / '-', kể cả có ghi CMND bố mẹ hoặc số GKS '01'):
           -> Không đối chiếu được đăng ký hệ thống -> BẮT BUỘC loại trừ 100% số tháng (valid_months = 0),
           -> TUYỆT ĐỐI không kết luận 'KHỚP' hay 'Hợp lệ', không tô màu xanh và tự động loại trừ GTGC khi tính lại Số kiểm tra trên 05-1.
        """
        from pit_workflow import export_yearly_tncn_with_audit, reconcile_existing_tncn_excel
        from tax_parser import parse_tax_xml
        from tms_extra_engine import parse_multi_income_files

        xml_2016 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>395</maTKhai><tenTKhai>Tờ khai QTT TNCN</tenTKhai>
        <KyKKhaiThue><kyKKhai>2016</kyKKhai><kyKKhaiTuNgay>01/01/2016</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2016</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2017-03-25</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0100000001</mst><tenNNT>CTY KIEM TRA</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <PLuc>
      <PLuc_05_1_BK_QTT>
        <BCaoCTietCNhan>
          <CTietCNhan>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>012345678</ct09><ct10>1</ct10>
            <ct11>200000000</ct11><ct14>1</ct14><ct15>151200000</ct15><ct19>48800000</ct19><ct20>2440000</ct20><ct22>2440000</ct22>
          </CTietCNhan>
        </BCaoCTietCNhan>
      </PLuc_05_1_BK_QTT>
      <PLuc_05_2_BK_QTT>
        <BCaoCTietCNhan>
          <CTietCNhan>
            <ct07>Trần Vãng Lai</ct07><ct08>8000000002</ct08><ct09>012345679</ct09><ct10>0</ct10>
            <ct11>10000000</ct11><ct15>0</ct15>
          </CTietCNhan>
        </BCaoCTietCNhan>
      </PLuc_05_2_BK_QTT>
      <PLuc_05_3_BK_QTT>
        <BCaoCTietNPT>
          <CTietNPT>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>Nguyễn Bé Chưa Có MST</ct09>
            <ct10>01/05/2012</ct10><ct11></ct11><ct13>012345678</ct13>
            <ct14_ten>Con</ct14_ten><ct21>01/2016</ct21><ct22>12/2016</ct22>
          </CTietNPT>
        </BCaoCTietNPT>
      </PLuc_05_3_BK_QTT>
    </PLuc>
  </HSoKhaiThue>
</HSoThueDTu>"""

        # File TMS NPT có 1 con khác của Nguyễn Văn A có ghi CMND bố 012345678 -> NPT không có MST TUYỆT ĐỐI không được khớp ké sang!
        tms_csv = (
            "19.11.2026 HIỂN THỊ DANH SÁCH ĐỘNG\n\nDanh sách kết quả\n"
            "Ngày tạo,Ngày TĐ,MST NNT,Tên NNT,MST NPT,Tên NPT,Tên trạng thái NPT,Ngày sinh,CMND,Quan hệ,Tháng,Tháng,Mẫu BK/TK,Mã trạng t\n"
            "10.01.2016,10.01.2016,8000000001,Nguyễn Văn A,8900009999,Nguyễn Bé Khác,NNT đang hoạt động,01.01.2010,012345678,Con,12016,122016,16-TH,00\n"
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            xml_p = os.path.join(tmpdir, "05qtt_2016.xml")
            tms_p = os.path.join(tmpdir, "tms_npt.csv")
            d_mi = os.path.join(tmpdir, "tnnn")
            d_dir = os.path.join(tmpdir, "hkd")
            d_inc = os.path.join(tmpdir, "npt_tn")
            out_dir = os.path.join(tmpdir, "out")
            for p in (d_mi, d_dir, d_inc, out_dir):
                os.makedirs(p)

            with open(xml_p, "w", encoding="utf-8") as f:
                f.write(xml_2016)
            with open(tms_p, "w", encoding="utf-8") as f:
                f.write(tms_csv)

            # 1. File TNNN 16.xlsx: Có tiêu đề gộp chứa chữ 'TỔNG THU NHẬP CHỊU THUẾ', cột STT & Số nơi, KHÔNG có cột tiền!
            wb_mi16 = openpyxl.Workbook()
            ws_mi16 = wb_mi16.active
            ws_mi16.title = "Sheet1"
            ws_mi16.append(["DANH SÁCH CÁ NHÂN CÓ TỔNG THU NHẬP CHỊU THUẾ NHIỀU NƠI NĂM 2016"])
            ws_mi16.append(["STT", "MST cá nhân", "Họ và tên", "MST CQ chi trả", "Tên CQ chi trả", "Số nơi chi trả"])
            ws_mi16.append([1, "8000000001", "Nguyễn Văn A", "0100000001", "CTY KIEM TRA", 2])
            ws_mi16.append([2, "8000000001", "Nguyễn Văn A", "0109999999", "CTY NƠI KHÁC 2016", 2])
            ws_mi16.append([3, "8000000002", "Trần Vãng Lai", "0108888888", "CTY NƠI KHÁC B", 2])
            wb_mi16.save(os.path.join(d_mi, "TNNN 16.xlsx"))

            # 2. Đặt chung với file TNNN 2024 CÓ số tiền 150tr của chính cá nhân đó (chống rò số tiền 2024 sang 2016!)
            wb_mi24 = openpyxl.Workbook()
            ws_mi24 = wb_mi24.active
            ws_mi24.title = "2024"
            ws_mi24.append(["MST cá nhân", "Họ và tên", "MST CQ chi trả", "Tổng Thu nhập chịu thuế", "Tổng số thuế TNCN đã khấu trừ"])
            ws_mi24.append(["8000000001", "Nguyễn Văn A", "0109999999", 150_000_000, 0])
            wb_mi24.save(os.path.join(d_mi, "TNNN 24.xlsx"))

            # 3. File Danh bạ NPT & DS NPT có TN
            wb_dir = openpyxl.Workbook()
            ws_dir = wb_dir.active
            ws_dir.append(["MST NPT", "Họ tên NPT", "Loại NNT", "Trạng thái"])
            ws_dir.append(["8900008888", "Người Khác", "Cá nhân", "Đang hoạt động"])
            wb_dir.save(os.path.join(d_dir, "DanhBa.xlsx"))

            wb_inc = openpyxl.Workbook()
            ws_inc = wb_inc.active
            ws_inc.append(["MST NPT", "Họ tên NPT", "Năm", "Tổng thu nhập"])
            ws_inc.append(["8900008888", "Người Khác", 2016, 5_000_000])
            wb_inc.save(os.path.join(d_inc, "NPT_TN.xlsx"))

            # Kiểm tra parser trên file TNNN 16.xlsx
            recs16 = [r for r in parse_multi_income_files([d_mi]) if r.year == 2016]
            self.assertEqual(len(recs16), 3)
            for r16 in recs16:
                self.assertFalse(r16.has_amount_col)
                self.assertEqual(r16.tnct, 0.0)

            # Kiểm tra luồng Xuất từ XML
            decl = parse_tax_xml(xml_p)
            self.assertIsNone(decl.error, f"XML parse error: {decl.error}")
            created, stats = export_yearly_tncn_with_audit(
                [decl],
                out_dir,
                tms_npt_paths=[tms_p],
                multi_income_paths=[d_mi],
                npt_dir_paths=[d_dir],
                npt_income_paths=[d_inc],
            )
            self.assertEqual(len(created), 1)
            out_xlsx = created[0]

            # Kiểm tra stats: NPT không có MST -> matched = 0, loại trừ đủ 12 tháng (12 * 3.6tr = 43.2tr năm 2016!)
            self.assertEqual(stats[2016]["matched"], 0)
            self.assertEqual(stats[2016]["total_diff_months"], 12)
            self.assertEqual(stats[2016]["total_disallowed_amount"], 43_200_000)

            wb_out = openpyxl.load_workbook(out_xlsx, data_only=False)
            ws1 = wb_out["05-1"]
            ws2 = wb_out["05-2"]
            ws3 = wb_out["05-3"]

            # Kiểm tra 05-1 & 05-2: Ô tiền nơi khác PHẢI RỖNG ("" hoặc None), KHÔNG ĐƯỢC CÓ SỐ TIỀN BỊA HAY 0!
            self.assertIn(ws1["AE4"].value, ("", None))
            self.assertIn("Bảng TMS năm 2016 không có số tiền", str(ws1["AF4"].value))
            self.assertNotIn("đ", str(ws1["AF4"].value))
            self.assertIn(ws2["R4"].value, ("", None))
            self.assertIn("Bảng TMS năm 2016 không có số tiền", str(ws2["S4"].value))

            # Kiểm tra dòng Tổng của 05-1 ('Tổng' ở cột A dòng 5) được điền đủ công thức SUM
            self.assertEqual(ws1["AB5"].value, "=SUM(AB4:AB4)")

            # Kiểm tra 05-3: NPT không có MST -> Số tháng hợp lệ S4 = 0, không có bất kỳ chữ 'KHỚP' hay 'Hợp lệ' ở V/W/X, không tô xanh!
            self.assertEqual(ws3["S4"].value, 0)
            self.assertIn("NPT KHÔNG CÓ MÃ SỐ THUẾ", str(ws3["V4"].value))
            self.assertIn("Không có MST NPT", str(ws3["W4"].value))
            self.assertIn("Không có MST NPT", str(ws3["X4"].value))
            self.assertNotEqual(ws3["N4"].fill.start_color.rgb[-6:], "E2EFDA")
            self.assertNotEqual(ws3["W4"].fill.start_color.rgb[-6:], "E2EFDA")
            self.assertNotEqual(ws3["X4"].fill.start_color.rgb[-6:], "E2EFDA")

            # Kiểm tra cả luồng 'Đối chiếu trên Excel đã có' (tax_year=None) -> Phải tự nhận diện đúng năm 2016 (108tr), KHÔNG rò sang 2024!
            st_re = reconcile_existing_tncn_excel(
                out_xlsx,
                tms_npt_paths=[tms_p],
                multi_income_paths=[d_mi],
                npt_dir_paths=[d_dir],
                npt_income_paths=[d_inc],
            )
            self.assertEqual(st_re["matched"], 0)
            self.assertEqual(st_re["total_disallowed_amount"], 43_200_000)
            wb_re = openpyxl.load_workbook(out_xlsx, data_only=False)
            self.assertIn(wb_re["05-1"]["AE4"].value, ("", None))
            self.assertIn("Bảng TMS năm 2016 không có số tiền", str(wb_re["05-1"]["AF4"].value))
            self.assertIn("108000000", str(wb_re["05-1"]["AC4"].value))
            self.assertIn("LOẠI TRỪ GTGC NPT", str(wb_re["05-1"]["AC4"].value))

    def test_v20_053_partial_year_blank_end_reversed_tms_03_2016_03_2013_and_interactive_formulas(self) -> None:
        """
        Khóa cứng nghiệp vụ tính số tháng trên 05-3 & TMS đảo ngược & công thức động giải trình:
        1. Trên 05-3 năm 2016 (TT156 maTKhai=395, có ct15/ct16 là Quyển số/Số GKS, ct22 Đến tháng để trống):
           - Không được nhặt nhầm ct16 (Số GKS) sang cột Đến tháng!
           - Đăng ký từ 02/2016 (Đến tháng trống) -> tính trong năm 2016 là 11 tháng (02/2016..12/2016).
           - Đăng ký từ 01/2016 (Đến tháng trống) -> tính trong năm 2016 là 12 tháng (01/2016..12/2016).
        2. Trên TMS bị ngược '03/2016 | 03/2013' -> tự đảo lại thành 03/2013 đến 03/2016:
           - So với 05-3 (02/2016..trống = 11 tháng): hợp lệ 2 tháng (T2..T3/2016), loại 9 tháng!
           - So với 05-3 (01/2016..trống = 12 tháng): hợp lệ 3 tháng (T1..T3/2016), loại 9 tháng!
        3. Trên 05-1 giữ 100% công thức Excel động tham chiếu trực tiếp cả H (TNCT), L (Số NPT), M (GTGC), Q (TNTT) và 05-3!U.
        """
        from pit_workflow import export_yearly_tncn_with_audit
        from tax_parser import parse_tax_xml

        xml_2016 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>395</maTKhai><tenTKhai>Tờ khai QTT TNCN</tenTKhai>
        <KyKKhaiThue><kyKKhai>2016</kyKKhai><kyKKhaiTuNgay>01/01/2016</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2016</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2017-03-25</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0100000001</mst><tenNNT>CTY KIEM TRA</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <PLuc>
      <PLuc_05_1_BK_QTT>
        <BCaoCTietCNhan>
          <CTietCNhan>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>012345678</ct09><ct10>1</ct10>
            <ct11>240000000</ct11><ct14>2</ct14><ct15>190800000</ct15><ct19>49200000</ct19><ct20>2460000</ct20><ct22>2460000</ct22>
          </CTietCNhan>
        </BCaoCTietCNhan>
      </PLuc_05_1_BK_QTT>
      <PLuc_05_3_BK_QTT>
        <BCaoCTietNPT>
          <CTietNPT>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>Nguyễn Bé Một</ct09>
            <ct10>01/05/2012</ct10><ct11>8900000001</ct11><ct15>01</ct15><ct16>125</ct16>
            <ct14_ten>Con</ct14_ten><ct21>02/2016</ct21><ct22></ct22>
          </CTietNPT>
          <CTietNPT>
            <ct07>Nguyễn Văn A</ct07><ct08>8000000001</ct08><ct09>Nguyễn Bé Hai</ct09>
            <ct10>10/08/2011</ct10><ct11>8900000002</ct11><ct15>02</ct15><ct16>258</ct16>
            <ct14_ten>Con</ct14_ten><ct21>01/2016</ct21><ct22></ct22>
          </CTietNPT>
        </BCaoCTietNPT>
      </PLuc_05_3_BK_QTT>
    </PLuc>
  </HSoKhaiThue>
</HSoThueDTu>"""

        # TMS ghi ngược: Từ tháng = 03/2016, Đến tháng = 03/2013 -> phải tự đảo thành 03/2013..03/2016!
        tms_csv = (
            "19.11.2026 HIỂN THỊ DANH SÁCH ĐỘNG\n\nDanh sách kết quả\n"
            "Ngày tạo,Ngày TĐ,MST NNT,Tên NNT,MST NPT,Tên NPT,Tên trạng thái NPT,Ngày sinh,CMND,Quan hệ,Tháng,Tháng,Mẫu BK/TK,Mã trạng t\n"
            "15.03.2016,15.03.2016,8000000001,Nguyễn Văn A,8900000001,Nguyễn Bé Một,NNT đang hoạt động,01.05.2012,,Con,03/2016,03/2013,16-TH,00\n"
            "15.03.2016,15.03.2016,8000000001,Nguyễn Văn A,8900000002,Nguyễn Bé Hai,NNT đang hoạt động,10.08.2011,,Con,03/2016,03/2013,16-TH,00\n"
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            xml_p = os.path.join(tmpdir, "05qtt_2016.xml")
            tms_p = os.path.join(tmpdir, "tms_npt.csv")
            out_dir = os.path.join(tmpdir, "out")
            with open(xml_p, "w", encoding="utf-8") as f:
                f.write(xml_2016)
            with open(tms_p, "w", encoding="utf-8") as f:
                f.write(tms_csv)

            decl = parse_tax_xml(xml_p)
            created, stats = export_yearly_tncn_with_audit([decl], out_dir, tms_npt_paths=[tms_p])
            wb = openpyxl.load_workbook(created[0], data_only=False)
            ws3 = wb["05-3"]
            ws1 = wb["05-1"]

            # Cột K (Đến tháng gốc trên 05-3) phải để trống đúng XML, KHÔNG bị nhặt nhầm Số GKS 125/258!
            self.assertIn(ws3["K4"].value, ("", None))
            self.assertIn(ws3["K5"].value, ("", None))

            # Dòng 4: ĐK từ 02/2016..trống -> L4 = 11 tháng; TMS 03/2013..03/2016 -> S4 = 2 tháng, loại 9 tháng!
            self.assertEqual(ws3["L4"].value, 11)
            self.assertEqual(ws3["P4"].value, "03/2013")
            self.assertEqual(ws3["Q4"].value, "03/2016")
            self.assertEqual(ws3["S4"].value, 2)
            self.assertEqual(ws3["T4"].value, "=MAX(0,L4-S4)")

            # Dòng 5: ĐK từ 01/2016..trống -> L5 = 12 tháng; TMS 03/2013..03/2016 -> S5 = 3 tháng, loại 9 tháng!
            self.assertEqual(ws3["L5"].value, 12)
            self.assertEqual(ws3["P5"].value, "03/2013")
            self.assertEqual(ws3["Q5"].value, "03/2016")
            self.assertEqual(ws3["S5"].value, 3)
            self.assertEqual(ws3["T5"].value, "=MAX(0,L5-S5)")

            # Tổng số tháng loại trừ = 9 + 9 = 18 tháng (18 * 3.6tr = 64.8tr)
            self.assertEqual(stats[2016]["total_diff_months"], 18)
            self.assertEqual(stats[2016]["total_disallowed_amount"], 64_800_000)

            # Trên 05-1 giữ 100% công thức động: X4 (SUMIF từ 05-3!U), Y4 (tính trực tiếp GTGC từ 05-3!S và tham chiếu H4, L4, Q4, AG4), AA4 (biểu lũy tiến trên Y4), AB4 (=MAX(0,AA4-Z4))
            self.assertTrue(str(ws1["X4"].value).startswith("="))
            self.assertIn("SUMIF('05-3'!$C$4:$C$5", str(ws1["X4"].value))
            y4_f = str(ws1["Y4"].value)
            self.assertTrue(y4_f.startswith("="))
            for col_ref in ("H4", "L4", "Q4", "AG4", "'05-3'!$S$4:$S$5"):
                self.assertIn(col_ref, y4_f)
            self.assertTrue(str(ws1["AA4"].value).startswith("="))
            self.assertEqual(ws1["AB4"].value, "=MAX(0,AA4-Z4)")

    def test_v21_051_risk_column_includes_detailed_npt_exclusion_reason(self) -> None:
        """Kiểm thử v2.1: Cột Cảnh báo rủi ro (AD) trên 05-1 phải ghi rõ lý do loại trừ NPT (Không có MST, ngoài kỳ ĐK TMS...) và giới hạn an toàn < 255 ký tự."""
        from pit_workflow import export_yearly_tncn_with_audit
        from tax_parser import parse_tax_xml

        xml_05qtt = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>953</maTKhai><tenTKhai>Tờ khai quyết toán thuế TNCN (05/QTT-TNCN)</tenTKhai>
        <KyKKhaiThue><kieuKy>Y</kieuKy><kyKKhai>2024</kyKKhai><kyKKhaiTuNgay>01/01/2024</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2024</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2025-03-20</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0300000998</mst><tenNNT>CONG TY GIA LAP REASON</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <CTieuTKhaiChinh/>
    <PLuc>
      <PL05_1_BK_QTT>
        <BK051>
          <ct07>NGUYEN VAN TEST</ct07><ct08>8000000001</ct08><ct09></ct09><ct10>1</ct10>
          <ct11>300000000</ct11><ct14>184800000</ct14><ct19>0</ct19><ct20>115200000</ct20><ct21>8000000</ct21><ct23>8000000</ct23>
        </BK051>
      </PL05_1_BK_QTT>
      <PL05_3_BK_QTT>
        <BK053>
          <ct07>NGUYEN VAN TEST</ct07><ct08>8000000001</ct08><ct09>BE MOT</ct09>
          <ct10>10/05/2020</ct10><ct11></ct11><ct14>Con</ct14><ct15>01/2024</ct15><ct16>12/2024</ct16>
        </BK053>
      </PL05_3_BK_QTT>
    </PLuc>
  </HSoKhaiThue>
</HSoThueDTu>"""
        with tempfile.TemporaryDirectory() as tmpdir:
            xml_p = os.path.join(tmpdir, "05qtt_2024.xml")
            out_dir = os.path.join(tmpdir, "out")
            os.makedirs(out_dir, exist_ok=True)
            with open(xml_p, "w", encoding="utf-8") as f:
                f.write(xml_05qtt)

            files, _ = export_yearly_tncn_with_audit(
                declarations=[parse_tax_xml(xml_p)],
                tms_npt_paths=[],
                out_dir=out_dir,
                year_from=2024,
                year_to=2024,
            )
            self.assertEqual(len(files), 1)
            wb = openpyxl.load_workbook(files[0], data_only=False)
            ws1 = wb["05-1"]
            ad4 = str(ws1["AD4"].value)
            self.assertTrue(ad4.startswith("="))
            self.assertIn("TRUY THU DO LOẠI TRỪ NPT:", ad4)
            self.assertIn("BE MOT", ad4)
            self.assertIn("Không có MST", ad4)
            self.assertIn("loại 12T", ad4)
            self.assertIn("NPT KHÔNG CÓ MÃ SỐ THUẾ", ad4)

    def test_v22_ptrr21_bctc_314_322_421_and_ledger_431_421(self) -> None:
        """Kiểm thử v2.2: Tiêu chí 21 PTRR (BCTC Mã 314/322/421 & Sổ TK 431/421) giữ nguyên bảng cũ và cảnh báo chi thưởng/cổ tức."""
        import datetime
        from pit_workflow import export_yearly_tncn_with_audit
        from tax_parser import TaxDeclaration, parse_tax_xml

        xml_05qtt = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue><maTKhai>953</maTKhai><tenTKhai>Tờ khai quyết toán thuế TNCN (05/QTT-TNCN)</tenTKhai>
        <KyKKhaiThue><kieuKy>Y</kieuKy><kyKKhai>2024</kyKKhai><kyKKhaiTuNgay>01/01/2024</kyKKhaiTuNgay><kyKKhaiDenNgay>31/12/2024</kyKKhaiDenNgay></KyKKhaiThue>
        <ngayLapTKhai>2025-03-20</ngayLapTKhai><soLan>0</soLan>
      </TKhaiThue>
      <NNT><mst>0300000776</mst><tenNNT>CONG TY GIA LAP PTRR21</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <CTieuTKhaiChinh><ct41>0</ct41><ct43>0</ct43><ct45>0</ct45><ct47>0</ct47></CTieuTKhaiChinh>
    <PLuc>
      <PL05_1_BK_QTT>
        <BK051>
          <ct07>NHAN VIEN A</ct07><ct08>8000000002</ct08><ct09></ct09><ct10>0</ct10>
          <ct11>120000000</ct11><ct14>132000000</ct14><ct19>0</ct19><ct20>0</ct20><ct21>0</ct21><ct23>0</ct23>
        </BK051>
      </PL05_1_BK_QTT>
    </PLuc>
  </HSoKhaiThue>
</HSoThueDTu>"""

        bctc_2024 = TaxDeclaration(
            file_path="bctc2024.xml",
            file_name="bctc2024.xml",
            mst="0300000776",
            ten_nnt="CONG TY GIA LAP PTRR21",
            ma_tkhai="BCTC",
            ten_tkhai="Báo cáo tài chính",
            ky_kkhai="2024",
            tu_ngay=datetime.date(2024, 1, 1),
            den_ngay=datetime.date(2024, 12, 31),
            tax_type="BCTC",
            indicators={
                "314_dau": 50_000_000,
                "314_cuoi": 80_000_000,
                "322_dau": 100_000_000,
                "322_cuoi": 40_000_000,   # Giảm 60tr!
                "421_dau": 500_000_000,
                "421_cuoi": 300_000_000,  # Giảm 200tr!
            },
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            xml_p = os.path.join(tmpdir, "05qtt_2024.xml")
            ledger_p = os.path.join(tmpdir, "so_2024.xlsx")
            out_dir = os.path.join(tmpdir, "out")
            os.makedirs(out_dir, exist_ok=True)
            with open(xml_p, "w", encoding="utf-8") as f:
                f.write(xml_05qtt)

            wb_l = openpyxl.Workbook()
            ws_l = wb_l.active
            ws_l.append(["Ngày chứng từ", "Số CT", "Diễn giải", "TK Nợ", "TK Có", "Phát sinh Nợ", "Phát sinh Có"])
            ws_l.append(["15/06/2024", "PC01", "Chi thưởng lễ từ quỹ KTPL", "431", "111", 30_000_000, 0])
            ws_l.append(["20/09/2024", "PC02", "Chia cổ tức lợi nhuận", "421", "112", 200_000_000, 0])
            wb_l.save(ledger_p)

            files, _ = export_yearly_tncn_with_audit(
                declarations=[parse_tax_xml(xml_p), bctc_2024],
                tms_npt_paths=[],
                ledger_paths=[ledger_p],
                out_dir=out_dir,
                year_from=2024,
                year_to=2024,
            )
            self.assertEqual(len(files), 1)
            wb = openpyxl.load_workbook(files[0], data_only=False)
            self.assertIn("DoiChieu_QuyLuong_334", wb.sheetnames)
            ws = wb["DoiChieu_QuyLuong_334"]
            # Bảng cũ 1..5 giữ nguyên + thêm dòng 6 (TK 431) & dòng 7 (TK 421)
            self.assertEqual(ws.cell(9, 1).value, 6)
            self.assertEqual(ws.cell(9, 3).value, 30_000_000)
            self.assertEqual(ws.cell(10, 1).value, 7)
            self.assertEqual(ws.cell(10, 3).value, 200_000_000)
            # Bảng PTRR-21 BCTC (314, 322, 421)
            labels = [str(ws.cell(r, 2).value or "") for r in range(1, ws.max_row + 1)]
            r_314 = next(i + 1 for i, lb in enumerate(labels) if "Mã [314]" in lb)
            r_322 = next(i + 1 for i, lb in enumerate(labels) if "Mã [322]" in lb)
            r_421 = next(i + 1 for i, lb in enumerate(labels) if "Mã [421]" in lb)
            self.assertEqual(ws.cell(r_314, 3).value, 50_000_000)
            self.assertEqual(ws.cell(r_314, 4).value, 80_000_000)
            self.assertEqual(ws.cell(r_322, 5).value, f"=D{r_322}-C{r_322}")
            self.assertIn("QUỸ KTPL GIẢM", str(ws.cell(r_322, 6).value))
            self.assertIn("LN CHƯA PP GIẢM", str(ws.cell(r_421, 6).value))

    def test_multi_income_thue_tncn_column_header_recognized(self) -> None:
        """Khóa cứng: Cột 'Thuế TNCN' cạnh 'Thu nhập chịu thuế TNCN' phải được nhận diện là thuế đã khấu trừ."""
        from tms_extra_engine import parse_multi_income_files

        with tempfile.TemporaryDirectory() as tmpdir:
            mi_path = os.path.join(tmpdir, "tms_tnnn_thue_tncn.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "05-2"
            ws.append([
                "STT",
                "MST cá nhân",
                "Họ và tên",
                "MST tổ chức chi trả",
                "Loại bảng kê",
                "Năm",
                "Thu nhập chịu thuế TNCN",
                "Thuế TNCN",
            ])
            ws.append([
                1,
                "0109000011",
                "Nguyen Van Gia Lap",
                "0109000099",
                "05-2/BK-QTT-TNCN",
                2024,
                50_000_000,
                5_000_000,
            ])
            wb.save(mi_path)

            recs = parse_multi_income_files([mi_path])
            self.assertEqual(len(recs), 1)
            self.assertEqual(recs[0].year, 2024)
            self.assertEqual(recs[0].tnct, 50_000_000.0)
            self.assertEqual(recs[0].thue_kt, 5_000_000.0)

    def test_uq_disqualified_only_and_with_npt_exclusion_formulas(self) -> None:
        """
        Khóa cứng công thức trên 05-1 khi KHÔNG ĐỦ ĐK UQ:
        - Chỉ loại UQ (X=0): Z = T (phải nộp), AA = R (đã khấu trừ), AB = MAX(0, R - T) = U (nộp thừa).
        - Vừa loại NPT (X>0) vừa loại UQ: Z = T, AA = PIT(Y) + U, AB = MAX(0, AA - Z).
        """
        from pit_workflow import add_quick_test_formulas_051_052

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "05-1"
        ws.cell(4, 1, 1)
        ws.cell(4, 2, "Nguyen Van Mau")
        ws.cell(4, 3, "0109000012")
        ws.cell(4, 6, "[X]")          # Ủy quyền QT
        ws.cell(4, 8, 200_000_000)    # TNCT
        ws.cell(4, 13, 132_000_000)   # GTGC
        ws.cell(4, 17, 68_000_000)    # TNTT
        ws.cell(4, 18, 10_000_000)    # R: Đã khấu trừ
        ws.cell(4, 20, 6_000_000)     # T: Tổng phải nộp
        ws.cell(4, 21, 4_000_000)     # U: Đã nộp thừa
        ws.cell(4, 32, "KHÔNG ĐỦ ĐK UQ: Có TN 05-1 tại nơi khác")

        add_quick_test_formulas_051_052(wb, tax_year=2024)
        self.assertIn(",T4,R4)", str(ws["Z4"].value))
        aa_formula = str(ws["AA4"].value)
        self.assertIn('ISNUMBER(SEARCH("KHÔNG ĐỦ ĐK UQ",AF4))', aa_formula)
        self.assertIn("IF(X4>0,(", aa_formula)
        self.assertIn(")+U4,R4)", aa_formula)
        self.assertEqual(ws["AB4"].value, "=MAX(0,AA4-Z4)")
        self.assertIn("KHÔNG ĐỦ ĐK UQ (THU HỒI SỐ NỘP THỪA)", str(ws["AD4"].value))

    def test_non_uq_monthly_average_and_direct_053_npt_deduction(self) -> None:
        """
        Khóa cứng 2 nguyên tắc:
        1. Nhóm Không ủy quyền (F trống): có cột AG (Số tháng thực tế, mặc định 12), tính GTGC theo AG tháng
           và chia trung bình AG tháng -> biểu tháng -> nhân lại AG tháng trên AA.
        2. Khi 05-3 đã đối chiếu (S = [DC8], U = [DC10]): Y lấy trực tiếp số tháng NPT hợp lệ trên 05-3!S,
           KHÔNG trừ ngược M - X (tránh ăn vào giảm trừ bản thân khi đơn vị ghi L NPT nhưng chưa trừ trong M).
        """
        from pit_workflow import add_quick_test_formulas_051_052

        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "05-1"
        ws1.cell(4, 1, 1)
        ws1.cell(4, 2, "Tran Van Gia Lap")
        ws1.cell(4, 3, "0109000022")
        ws1.cell(4, 6, "")             # Không ủy quyền
        ws1.cell(4, 8, 200_000_000)    # TNCT 6 tháng
        ws1.cell(4, 12, 2)             # Ghi 2 NPT nhưng M chỉ trừ bản thân
        ws1.cell(4, 13, 132_000_000)   # M = 132tr
        ws1.cell(4, 18, 3_900_000)     # R: Đã khấu trừ
        ws1.cell(4, 33, 6)             # AG = 6 tháng làm việc thực tế

        ws3 = wb.create_sheet("05-3")
        ws3.cell(3, 19, "[DC8]")
        ws3.cell(3, 21, "[DC10]")
        ws3.cell(4, 2, "Tran Van Gia Lap")
        ws3.cell(4, 3, "0109000022")
        ws3.cell(4, 19, 0)             # S4: 0 tháng hợp lệ
        ws3.cell(4, 21, 105_600_000)   # U4: 24 tháng bị loại

        add_quick_test_formulas_051_052(wb, tax_year=2024)
        self.assertEqual(ws1["AG4"].value, 6)
        y4 = str(ws1["Y4"].value)
        self.assertIn("'05-3'!$S$4:$S$4", y4)
        self.assertIn("MAX(1,MIN(12,AG4))*11000000", y4)
        self.assertNotIn("M4-X4", y4)

        aa4 = str(ws1["AA4"].value)
        self.assertIn("(Y4/MAX(1,MIN(12,AG4)))", aa4)
        self.assertIn(")*MAX(1,MIN(12,AG4))", aa4)

    def test_npt_hkd_partial_year_closure_and_incomplete_close(self) -> None:
        """
        Khóa cứng nghiệp vụ NPT là Hộ kinh doanh:
        1. HKD thành lập 01/2017, đã đóng mã tháng 08/2017:
           - Năm 2017 (01-12/2017): loại 8 tháng (01-08/2017), giữ 4 tháng hợp lệ (09-12/2017 -> S=4).
           - Năm 2018 (01-12/2018): không giao thoa -> Hợp lệ (0 tháng bị loại).
        2. HKD chưa hoàn thành thủ tục đóng MST -> luôn không hợp lệ (loại 100%, S=0).
        """
        from tms_extra_engine import evaluate_npt_hkd_in_period, parse_npt_directory_files
        from pit_workflow import apply_extra_tms_checks

        with tempfile.TemporaryDirectory() as tmpdir:
            dir_path = os.path.join(tmpdir, "danh_ba_hkd.xlsx")
            wb_d = openpyxl.Workbook()
            ws_d = wb_d.active
            ws_d.append(["MST", "Họ tên", "Loại NNT", "Trạng thái", "Ngày cấp", "Ngày đóng"])
            ws_d.append(["0109000031", "NPT Dong Ma 082017", "Hộ kinh doanh", "Đã đóng MST", "2017-01-05", "2017-08-20"])
            ws_d.append(["0109000032", "NPT Chua Hoan Thanh", "Hộ kinh doanh", "NNT ngừng hoạt động nhưng chưa hoàn thành thủ tục đóng MST", "2016-03-01", "2017-06-01"])
            wb_d.save(dir_path)

            recs = parse_npt_directory_files([dir_path])
            self.assertEqual(len(recs), 2)

            # Kiểm tra năm 2017: đóng mã 08/2017 -> loại 8/12 tháng
            err17, ex17, msg17 = evaluate_npt_hkd_in_period("0109000031", "", (2017, 1), (2017, 12), recs)
            self.assertTrue(err17)
            self.assertEqual(ex17, 8)
            self.assertIn("LOẠI 8/12 THÁNG", msg17)

            # Kiểm tra năm 2018: đã đóng trước 2018 -> Hợp lệ
            err18, ex18, _ = evaluate_npt_hkd_in_period("0109000031", "", (2018, 1), (2018, 12), recs)
            self.assertFalse(err18)
            self.assertEqual(ex18, 0)

            # Kiểm tra HKD chưa hoàn thành thủ tục đóng MST ở năm 2018 -> vẫn loại 100% (-1)
            err_inc, ex_inc, msg_inc = evaluate_npt_hkd_in_period("0109000032", "", (2018, 1), (2018, 12), recs)
            self.assertTrue(err_inc)
            self.assertEqual(ex_inc, -1)
            self.assertIn("KHÔNG HỢP LỆ", msg_inc)

            # Kiểm tra tích hợp lên sheet 05-3 năm 2017: S4 từ 12 -> 4 tháng (giữ 09-12/2017), S5 -> 0
            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "05-1"
            ws3 = wb.create_sheet("05-3")
            ws3.cell(3, 19, "[DC8]")
            ws3.cell(3, 20, "[DC9]")
            ws3.cell(4, 2, "NLD 1")
            ws3.cell(4, 4, "NPT Dong Ma 082017")
            ws3.cell(4, 6, "0109000031")
            ws3.cell(4, 10, "01/2017")
            ws3.cell(4, 11, "12/2017")
            ws3.cell(4, 12, 12)
            ws3.cell(4, 19, 12)

            ws3.cell(5, 2, "NLD 2")
            ws3.cell(5, 4, "NPT Chua Hoan Thanh")
            ws3.cell(5, 6, "0109000032")
            ws3.cell(5, 10, "01/2017")
            ws3.cell(5, 11, "12/2017")
            ws3.cell(5, 12, 12)
            ws3.cell(5, 19, 12)

            apply_extra_tms_checks(wb, 2017, "0109000099", npt_dir_records=recs)
            self.assertEqual(ws3["S4"].value, 4)
            self.assertEqual(ws3["S5"].value, 0)

    def test_non_uq_actual_months_formula_with_partial_npt(self) -> None:
        """
        Khóa cứng công thức tính cột AG (Số tháng làm việc thực tế cho nhóm Không ủy quyền):
        - Có 05-3 đối chiếu: (M - SUMIF('05-3'!$L) * 4.4tr) / 11tr
          (VD: Làm 10 tháng [110tr] + NPT 5 tháng [22tr] -> M = 132tr -> AG phải ra 10 tháng, không phải 12 hoặc 8.57).
        - Không có 05-3 đối chiếu: M / (11tr + L * 4.4tr).
        """
        from pit_workflow import add_quick_test_formulas_051_052

        # Trường hợp 1: Có sheet 05-3 đã đối chiếu (L=5 tháng NPT, M=132tr -> 10 tháng làm việc thực tế)
        wb1 = openpyxl.Workbook()
        ws1 = wb1.active
        ws1.title = "05-1"
        ws1.cell(4, 2, "Nguyen Van Gia Lap")
        ws1.cell(4, 3, "8000000001")
        ws1.cell(4, 6, "")  # Không ủy quyền
        ws1.cell(4, 8, 250_000_000)
        ws1.cell(4, 12, 1)  # Số NPT = 1
        ws1.cell(4, 13, 132_000_000)  # 10 * 11tr + 5 * 4.4tr

        ws3 = wb1.create_sheet("05-3")
        ws3.cell(3, 19, "[DC8]")
        ws3.cell(3, 21, "[DC10]")
        ws3.cell(4, 2, "Nguyen Van Gia Lap")
        ws3.cell(4, 3, "8000000001")
        ws3.cell(4, 12, 5)  # Số tháng NPT gốc trên 05-3
        ws3.cell(4, 19, 5)
        ws3.cell(4, 21, 0)

        add_quick_test_formulas_051_052(wb1, tax_year=2024)
        ag_with_053 = str(ws1["AG4"].value)
        self.assertIn("SUMIF('05-3'!$C$4:$C$4,C4,'05-3'!$L$4:$L$4)", ag_with_053)
        self.assertIn("*4400000)/11000000", ag_with_053)

        # Trường hợp 2: Không có sheet 05-3 đối chiếu -> dùng M / (11tr + L * 4.4tr)
        wb2 = openpyxl.Workbook()
        ws2_1 = wb2.active
        ws2_1.title = "05-1"
        ws2_1.cell(4, 2, "Tran Thi Gia Lap")
        ws2_1.cell(4, 3, "8000000002")
        ws2_1.cell(4, 6, "")
        ws2_1.cell(4, 8, 120_000_000)
        ws2_1.cell(4, 12, 1)
        ws2_1.cell(4, 13, 77_000_000)  # 5 tháng * (11tr + 4.4tr)

        add_quick_test_formulas_051_052(wb2, tax_year=2024)
        ag_no_053 = str(ws2_1["AG4"].value)
        self.assertIn("M4/(11000000+MAX(0,L4)*4400000)", ag_no_053)

    def test_051_le_3_months_no_bh_10pct_and_052_under_2m_0pct(self) -> None:
        """
        Khóa cứng:
        - 05-1: Thu nhập <= 3 tháng (AG <= 3) không đóng bảo hiểm (O = 0) & Không UQ -> tạm trích 10% (nếu TNCT >= 2tr).
        - 05-2: Cá nhân cư trú (M = 10%) thu nhập dưới 2tr (G < 2,000,000) -> không trích 10% (O = 0).
        """
        from pit_workflow import add_quick_test_formulas_051_052

        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "05-1"
        ws1.cell(4, 1, 1)
        ws1.cell(4, 2, "Nhan Vien Thu Viec")
        ws1.cell(4, 3, "0109000041")
        ws1.cell(4, 6, "")             # Không UQ
        ws1.cell(4, 8, 15_000_000)     # TNCT 3 tháng
        ws1.cell(4, 15, 0)             # O4: Không đóng BH
        ws1.cell(4, 18, 0)             # R4: Chưa khấu trừ
        ws1.cell(4, 33, 3)             # AG4: 3 tháng (<= 3)

        ws2 = wb.create_sheet("05-2")
        ws2.cell(4, 1, 1)
        ws2.cell(4, 2, "CTV Duoi 2tr")
        ws2.cell(4, 3, "0109000042")
        ws2.cell(4, 6, "")             # Cư trú
        ws2.cell(4, 7, 1_500_000)      # G4 < 2tr
        ws2.cell(4, 11, 0)

        add_quick_test_formulas_051_052(wb, tax_year=2024)
        aa4 = str(ws1["AA4"].value)
        self.assertIn("AG4<=3,O4=0", aa4)
        self.assertIn("ROUND(MAX(0,H4-J4-K4)*0.1,0)", aa4)
        self.assertIn("TẠM TRÍCH 10% (HĐ <= 3 THÁNG KHÔNG ĐÓNG BH)", str(ws1["AD4"].value))
        # Khóa cứng cân bằng dấu ngoặc () cho toàn bộ công thức trên 05-1 và 05-2
        for col_f in (ws1["X4"].value, ws1["Y4"].value, ws1["Z4"].value, ws1["AA4"].value, ws1["AB4"].value, ws1["AC4"].value, ws1["AD4"].value, ws2["O4"].value):
            s_f = str(col_f)
            if s_f.startswith("="):
                self.assertEqual(s_f.count("("), s_f.count(")"), f"Mất cân bằng ngoặc trong công thức: {s_f}")
        self.assertEqual(ws2["O4"].value, "=IF(AND(M4=0.1,G4<2000000),0,ROUND(MAX(0,G4-I4-J4)*M4,0))")

    def test_missing_053_registration_triggers_npt_exclusion_and_note(self) -> None:
        """
        Khóa cứng nghiệp vụ: Khi sheet 05-3 có dữ liệu đối chiếu, nếu NLĐ trên 05-1 có kê
        giảm trừ NPT nhưng KHÔNG có mặt trên bảng kê 05-3:
        - Cột X phải tự động loại phần GTGC NPT kê khai (không trả về 0).
        - Cột AD phải ghi rõ lý do: 'Không tìm thấy thông tin đăng ký NPT của NLĐ tại bảng kê 05-3'.
        """
        from pit_workflow import add_quick_test_formulas_051_052

        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "05-1"
        # Dòng 4: NLĐ A có kê 1 NPT (M=184.8tr), nhưng KHÔNG có trên 05-3
        ws1.cell(4, 2, "Nguyen Van A Gia Lap")
        ws1.cell(4, 3, "8000000011")
        ws1.cell(4, 6, "X")
        ws1.cell(4, 8, 300_000_000)
        ws1.cell(4, 12, 1)
        ws1.cell(4, 13, 184_800_000)
        # Dòng 5: NLĐ B có trên 05-3
        ws1.cell(5, 2, "Tran Thi B Gia Lap")
        ws1.cell(5, 3, "8000000022")
        ws1.cell(5, 6, "X")
        ws1.cell(5, 8, 300_000_000)
        ws1.cell(5, 12, 1)
        ws1.cell(5, 13, 184_800_000)

        ws3 = wb.create_sheet("05-3")
        ws3.cell(3, 19, "[DC8]")
        ws3.cell(3, 21, "[DC10]")
        ws3.cell(4, 2, "Tran Thi B Gia Lap")
        ws3.cell(4, 3, "8000000022")
        ws3.cell(4, 12, 12)
        ws3.cell(4, 19, 12)
        ws3.cell(4, 21, 0)

        add_quick_test_formulas_051_052(wb, tax_year=2024)

        x4 = str(ws1["X4"].value)
        ad4 = str(ws1["AD4"].value)
        ad5 = str(ws1["AD5"].value)

        self.assertIn("COUNTIF('05-3'!$C$4:$C$4,C4)", x4)
        self.assertIn("MAX(0,M4-(", x4)
        self.assertIn("Không tìm thấy thông tin đăng ký NPT của NLĐ tại bảng kê 05-3", ad4)
        self.assertNotIn("Không tìm thấy thông tin đăng ký NPT của NLĐ tại bảng kê 05-3", ad5)

        for col_f in (ws1["X4"].value, ws1["Y4"].value, ws1["AD4"].value, ws1["X5"].value, ws1["AD5"].value):
            s_f = str(col_f)
            if s_f.startswith("="):
                self.assertEqual(s_f.count("("), s_f.count(")"), f"Mất cân bằng ngoặc: {s_f}")

    def test_multi_income_nfc_shift_and_dual_tnct_columns(self) -> None:
        """
        Khóa cứng 3 lỗi đọc số tiền Thu nhập nhiều nơi TMS:
        1. Tiêu đề dùng Unicode tổ hợp (NFD).
        2. Dữ liệu bị lệch 1 cột so với tiêu đề (do colspan HTML khi xuất từ TMS).
        3. Bảng có 2 cột 'Tổng Thu nhập chịu thuế' (cột 1 của 05-1 = 0, cột 2 của 05-2 = 45tr -> lấy được 45tr).
        """
        import unicodedata
        from tms_extra_engine import parse_multi_income_files

        with tempfile.TemporaryDirectory() as tmpdir:
            fp = os.path.join(tmpdir, "TNNN_2024_shifted.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "2024"
            nfd_hdrs = [
                unicodedata.normalize("NFD", h)
                for h in [
                    "STT", "MST cá nhân", "Họ và tên", "MST CQ chi trả", "Loại bảng kê",
                    "Tổng Thu nhập chịu thuế", "Tổng số thuế TNCN đã khấu trừ",
                    "Tổng Thu nhập chịu thuế", "Tổng số thuế TNCN đã khấu trừ",
                ]
            ]
            ws.append(nfd_hdrs)
            # Dữ liệu bị lệch sang phải 1 cột so với tiêu đề
            ws.append([1, "", "0109000051", "Nguyen Gia Lap", "0109000088", "05-2", 0, 0, 45_000_000, 4_500_000])
            wb.save(fp)

            recs = parse_multi_income_files([fp])
            self.assertEqual(len(recs), 1)
            self.assertEqual(recs[0].mst_nnt, "0109000051")
            self.assertEqual(recs[0].mst_tcct, "0109000088")
            self.assertEqual(recs[0].tnct, 45_000_000.0)
            self.assertEqual(recs[0].thue_kt, 4_500_000.0)


if __name__ == "__main__":
    unittest.main()
