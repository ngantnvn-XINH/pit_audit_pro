# -*- coding: utf-8 -*-
"""Khóa cứng lỗi đọc file TMS NPT: tiêu đề 'Tên người nộp thuế' và ô tiêu đề gộp cột (colspan). Dữ liệu giả 100%."""
import os
import tempfile
import unittest

from npt_tms_engine import parse_tms_npt_file

HDR = ["Ngày tạo", "Ngày TĐ", "MST NNT", "Tên NNT", "MST NPT", "Tên người nộp thuế",
       "Tên trạng thái NPT", "Ngày sinh", "CMND", "Quan hệ", "Tháng", "Tháng", "MST CQCT"]
ROW = ["22.07.2026", "", "0300000001", "Nguyen A", "8900000001", "Nguyen B",
       "NNT đang hoạt động", "27.05.2026", "079200000001", "Con", "52.026", "", "0300000002"]


def _html(hdr_cells, row, span_idx=None):
    th = "".join(
        f'<th colspan="2">{x}</th>' if i == span_idx else f"<th>{x}</th>"
        for i, x in enumerate(hdr_cells)
    )
    td = "".join(f"<td>{x}</td>" for x in row)
    return f"<html><table><tr>{th}</tr><tr><td>Mã trạng t</td></tr><tr>{td}</tr></table></html>"


class TmsNptParseFixTests(unittest.TestCase):
    def _parse(self, html):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "npt.xls")
            with open(p, "w", encoding="utf-8") as f:
                f.write(html)
            return parse_tms_npt_file(p)

    def test_ten_npt_from_ten_nguoi_nop_thue(self):
        rows = self._parse(_html(HDR, ROW))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].ten_npt, "Nguyen B")
        self.assertEqual(rows[0].ten_nnt, "Nguyen A")
        self.assertEqual(rows[0].mst_npt, "8900000001")
        self.assertEqual(rows[0].tu_thang, (2026, 5))

    def test_colspan_header_keeps_columns_aligned(self):
        data = ROW[:2] + [""] + ROW[2:]  # dòng dữ liệu dư 1 ô do tiêu đề 'Ngày TĐ' gộp 2 cột
        rows = self._parse(_html(HDR, data, span_idx=1))
        self.assertEqual(len(rows), 1)
        r = rows[0]
        self.assertEqual((r.mst_nnt, r.mst_npt, r.ten_npt), ("0300000001", "8900000001", "Nguyen B"))
        self.assertEqual(r.trang_thai, "NNT đang hoạt động")
        self.assertEqual(r.ngay_sinh, "27.05.2026")
        self.assertEqual(r.cmnd, "079200000001")

class TmsNptShiftedDataTests(unittest.TestCase):
    """File xlsx TMS thật: dữ liệu lệch 1 ô sang phải so với tiêu đề (không có colspan để bù)."""

    def _parse_xlsx(self, rows):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Ngày kết xuất HIỂN THỊ DANH SÁCH ĐỘNG"])
        ws.append([])
        ws.append(HDR)
        ws.append(["Mã trạng t"])
        for r in rows:
            ws.append(r)
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "npt.xlsx")
            wb.save(p)
            return parse_tms_npt_file(p)

    def test_shifted_data_rows_are_realigned(self):
        shifted = ROW[:2] + [""] + ROW[2:]
        shifted2 = ["15.04.2026", "", ""] + ["0300000003", "Nguyen C", "8900000002", "Nguyen D",
                    "NNT đang hoạt động", "19.01.2018", "079200000002", "Con", "32.026", "", "0300000002"]
        rows = self._parse_xlsx([shifted, shifted2])
        self.assertEqual(len(rows), 2)
        for r, (nnt, npt, ten) in zip(rows, (("0300000001", "8900000001", "Nguyen B"),
                                            ("0300000003", "8900000002", "Nguyen D"))):
            self.assertEqual((r.mst_nnt, r.mst_npt, r.ten_npt), (nnt, npt, ten))
            self.assertEqual(r.trang_thai, "NNT đang hoạt động")
        self.assertEqual(rows[0].tu_thang, (2026, 5))
        self.assertEqual(rows[1].tu_thang, (2026, 3))
        self.assertEqual(rows[0].cmnd, "079200000001")

    def test_aligned_data_not_shifted(self):
        rows = self._parse_xlsx([ROW])
        self.assertEqual((rows[0].mst_nnt, rows[0].mst_npt), ("0300000001", "8900000001"))
        self.assertEqual(rows[0].ngay_sinh, "27.05.2026")

class TmsNptUnicodeTests(unittest.TestCase):
    def test_nfd_header_and_names_are_matched(self):
        import unicodedata
        hdr = [unicodedata.normalize("NFD", h) if "người" in h else h for h in HDR]
        row = ROW[:]
        row[5] = unicodedata.normalize("NFD", "Nguyễn B")
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "npt.xls")
            with open(p, "w", encoding="utf-8") as f:
                f.write(_html(hdr, row))
            rows = parse_tms_npt_file(p)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].ten_npt, "Nguyễn B")


if __name__ == "__main__":
    unittest.main()

