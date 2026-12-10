# -*- coding: utf-8 -*-
"""
Động cơ đọc & đối chiếu 3 nguồn dữ liệu mở rộng từ TMS cho PIT Audit Pro:
1. Thu nhập nhiều nơi -> Đối chiếu trực tiếp 05-1 (cảnh báo không đủ điều kiện Ủy quyền QT)
   & 05-2 (cảnh báo thuộc diện PHẢI khấu trừ 10% / không đủ điều kiện Cam kết 08/CK-TNCN).
2. Danh bạ Người phụ thuộc -> Đối chiếu 05-3 cảnh báo NPT là Hộ kinh doanh đang hoạt động
   trong thời gian giảm trừ (không hợp lệ).
3. Danh sách Người phụ thuộc có thu nhập -> Đối chiếu 05-3 cảnh báo NPT có thu nhập vượt ngưỡng
   (> 1tr/tháng [12tr/năm] cho <= 2025; > 3tr/tháng [36tr/năm] từ 2026) -> không đủ ĐK giảm trừ.

Hỗ trợ đọc mọi định dạng bảng phổ biến từ TMS: .xlsx, .xls (kể cả HTML/UTF-16 TSV), .csv.
"""

from __future__ import annotations

import datetime
import os
import re
import unicodedata
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Tuple

from npt_tms_engine import parse_ym, ym_idx
from tabular_reader import read_tabular_sheets
from xml_05qtt_parser import clean_mst


def _clean_text(val: Any) -> str:
    if val is None:
        return ""
    s = unicodedata.normalize("NFC", str(val))
    return re.sub(r"\s+", " ", s.replace("\xa0", " ").replace("\u200b", "")).strip()


def _clean_id(val: Any) -> str:
    s = _clean_text(val)
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s.replace(" ", "").upper()


def _id_match_variants(val: str) -> set:
    """Sinh tập khóa đối chiếu chống trượt khi Excel làm mất số 0 đầu của MST/CMND/CCCD."""
    s = _clean_id(val)
    if not s:
        return set()
    out = {s}
    digits_only = re.sub(r"[^0-9]", "", s)
    if digits_only and len(digits_only) >= 7:
        out.add(digits_only)
        stripped = digits_only.lstrip("0")
        if len(stripped) >= 7:
            out.add(stripped)
        if 7 <= len(digits_only) <= 10:
            out.add(digits_only.zfill(10))
        if 9 <= len(digits_only) <= 12:
            out.add(digits_only.zfill(12))
    return out


def _ids_equal(a: str, b: str) -> bool:
    va = _id_match_variants(a)
    vb = _id_match_variants(b)
    return bool(va and vb and (va & vb))


def _to_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = _clean_text(val)
    if not s:
        return 0.0
    # Xử lý định dạng số VN/quốc tế: '12,000,000' hoặc '12.000.000'
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if all(len(p) == 3 for p in parts[1:]):
            s = "".join(parts)
        else:
            s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and parts[0].lstrip("-").isdigit()):
            s = "".join(parts)
    try:
        return float(s)
    except ValueError:
        return 0.0


_FORM_CODE_STRIP_RE = re.compile(
    r"\b(?:05[-_/][123]|0[25][-_/\s]*qtt|16[-_/]th|20[-_/](?:đk|dk)|08[-_/]ck)\b",
    re.IGNORECASE,
)


def _extract_year_text(text: str, allow_two_digit: bool = False) -> Optional[int]:
    if not text:
        return None
    # 1. Ưu tiên năm 4 chữ số độc lập (tránh bắt nhầm ngày xuất file dạng 20260315)
    m4 = re.search(r"(?:^|[^0-9])(20[1-3]\d)(?:[^0-9]|$)", text)
    if m4:
        yr = int(m4.group(1))
        if 2010 <= yr <= 2035:
            return yr

    # 2. Hỗ trợ năm viết tắt 2 chữ số phổ biến trong tên file/sheet/thư mục (VD: 'TNNN 21', 'TNNN 16', '16_TNNN', 'Nam 21', 'QTT_23', '21')
    if allow_two_digit:
        cleaned = _FORM_CODE_STRIP_RE.sub(" ", text.lower()).strip()
        # Đi sau từ khóa nghiệp vụ: TNNN 21, TNNN 16, Nhieu noi 16, Nam 21, Ky 22, QTT 21, NPT 21...
        m2_kw = re.search(
            r"(?:tnnn|nhiều\s*nơi|nhieu\s*noi|qtt|nam|năm|ky|kỳ|tncn|npt|thue|thuế|tn)[\s_\-.]*(1[5-9]|2\d|3[0-5])(?:[^0-9]|$)",
            cleaned,
        )
        if m2_kw:
            return 2000 + int(m2_kw.group(1))
        # Đi trước từ khóa nghiệp vụ: '16 TNNN', '16_NhieuNoi', '21_TNNN'
        m2_pre = re.search(
            r"^(1[5-9]|2\d|3[0-5])[\s_\-.]+(?:tnnn|nhiều|nhieu|qtt|nam|năm|tncn|npt|ds|bc)",
            cleaned,
        )
        if m2_pre:
            return 2000 + int(m2_pre.group(1))
        # Hoặc đứng độc lập / cuối tên file/sheet/folder (VD: '16', '21', '22', 'BaoCao 21', 'DS_22')
        if not cleaned.startswith("sheet"):
            m2_end = re.search(r"(?:^|[\s_\-.])(1[5-9]|2\d|3[0-5])$", cleaned)
            if m2_end:
                return 2000 + int(m2_end.group(1))
    return None


def _extract_sheet_default_year(raw_rows: Sequence[Sequence[Any]], sheet_name: str, file_path: str, hdr_idx: int) -> Optional[int]:
    """
    Ưu tiên lấy năm chuẩn xác từ:
    (1) Tên sheet (VD: '2016', '2021', 'TNNN 16')
    (2) Tên file (VD: 'TNNN 16.xlsx', 'TNNN 21.xlsx', 'TNNN_2016.xls')
    (3) Thư mục cha trực tiếp (VD: '.../2016/...', '.../Nam 16/...')
    (4) Dòng tiêu đề PHÍA TRÊN bảng (raw_rows[:hdr_idx], chỉ bắt năm 4 chữ số 20xx để không bao giờ dính mã chỉ tiêu [20],[31] ở dòng header!).
    """
    y_sheet = _extract_year_text(sheet_name, allow_two_digit=True)
    if y_sheet:
        return y_sheet
    stem = os.path.splitext(os.path.basename(file_path))[0]
    y_fn = _extract_year_text(stem, allow_two_digit=True)
    if y_fn:
        return y_fn
    parent_dir = os.path.basename(os.path.dirname(os.path.abspath(file_path)))
    y_dir = _extract_year_text(parent_dir, allow_two_digit=True)
    if y_dir:
        return y_dir
    for row in raw_rows[:hdr_idx]:
        line = " ".join(_clean_text(c) for c in row if c is not None)
        if any(k in line.lower() for k in ("năm", "kỳ tính thuế", "kỳ quyết toán", "quyết toán", "tnnn")):
            y_hdr = _extract_year_text(line, allow_two_digit=False)
            if y_hdr:
                return y_hdr
    return None


def _combine_header_rows(raw_rows: Sequence[Sequence[Any]], hdr_idx: int) -> Tuple[List[str], int]:
    """
    Hỗ trợ tiêu đề gộp 2 tầng (rất phổ biến ở báo cáo TMS xuất Excel) và tự động bỏ qua dòng đánh số cột (1),(2)...
    LƯU Ý QUAN TRỌNG: Tuyệt đối KHÔNG gộp dòng Tiêu đề Báo cáo / Quốc hiệu (VD: 'DANH SÁCH CÁ NHÂN CÓ TỔNG THU NHẬP...')
    xuống dòng tiêu đề cột bên dưới để tránh biến cột STT/Mã thành cột Tổng TNCT!
    """
    cells_r1 = [_clean_text(c).lower() for c in raw_rows[hdr_idx]]
    non_empty_r1 = [c for c in cells_r1 if c]
    data_start = hdr_idx + 1
    cells_combined = list(cells_r1)

    _banner_phrases = (
        "danh sách", "báo cáo", "biểu tổng hợp", "cộng hòa xã hội", "độc lập - tự do",
        "tổng cục thuế", "cục thuế", "chi cục thuế", "hiển thị danh sách", "kỳ tính thuế",
    )
    is_banner_r1 = (
        len(non_empty_r1) < 3
        or any(len(c) > 55 for c in non_empty_r1)
        or any(bp in c for c in non_empty_r1 for bp in _banner_phrases)
    )

    if not is_banner_r1 and hdr_idx + 1 < len(raw_rows):
        sub_cells = [_clean_text(c).lower() for c in raw_rows[hdr_idx + 1]]
        sub_hits = sum(
            1 for sc in sub_cells
            if sc in ("mst", "mã số thuế", "họ tên", "họ và tên", "cmnd", "cccd", "tnct", "tên", "mã", "số tiền", "thuế")
            or any(k in sc for k in ("mst", "mã số thuế", "họ tên", "cccd", "cmnd", "thu nhập", "khấu trừ", "định danh", "bảng kê"))
        )
        has_mst_digits = any(re.fullmatch(r"\d{9,13}", sc.replace("-", "")) for sc in sub_cells if sc)
        if sub_hits >= 2 and not has_mst_digits:
            data_start = hdr_idx + 2
            max_len = max(len(cells_r1), len(sub_cells))
            last_parent = ""
            cells_combined = []
            _standalone_sub = (
                "stt", "số tt", "mst", "mã số thuế", "họ và tên", "họ tên", "tên cá nhân",
                "tên nnt", "cqt", "năm", "kỳ", "nguồn dữ liệu", "số cccd", "cmnd", "cccd", "ghi chú",
            )
            for ci in range(max_len):
                p_txt = cells_r1[ci] if ci < len(cells_r1) else ""
                s_txt = sub_cells[ci] if ci < len(sub_cells) else ""
                if p_txt:
                    last_parent = p_txt
                elif (
                    s_txt
                    and last_parent
                    and len(last_parent) <= 40
                    and not any(s_txt == st or s_txt.startswith(st + " ") for st in _standalone_sub)
                ):
                    p_txt = last_parent
                cells_combined.append(f"{p_txt} {s_txt}".strip())

    # Bỏ qua dòng chỉ số cột dạng (1), (2), [01], [02]...
    if data_start < len(raw_rows):
        chk = [_clean_text(c) for c in raw_rows[data_start] if _clean_text(c)]
        if chk and all(re.fullmatch(r"[\(\[]?\d{1,2}[\)\]]?", x) for x in chk[:6]):
            data_start += 1

    return cells_combined, data_start


def _parse_date_any(val: Any) -> Optional[datetime.date]:
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = _clean_text(val)
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    ym = parse_ym(s)
    if ym:
        return datetime.date(ym[0], ym[1], 1)
    return None


def _collect_tabular_paths(paths: Sequence[str]) -> List[str]:
    out: List[str] = []
    seen = set()
    for p in paths:
        if not p:
            continue
        if os.path.isdir(p):
            for r_dir, _, files in os.walk(p):
                for fn in files:
                    if fn.lower().endswith((".xlsx", ".xls", ".csv")) and not fn.startswith("~$"):
                        fp = os.path.normpath(os.path.join(r_dir, fn))
                        if fp not in seen:
                            seen.add(fp)
                            out.append(fp)
        elif os.path.isfile(p) and p.lower().endswith((".xlsx", ".xls", ".csv")) and not os.path.basename(p).startswith("~$"):
            fp = os.path.normpath(p)
            if fp not in seen:
                seen.add(fp)
                out.append(fp)
    return out


# =============================================================================
# 1. THU NHẬP NHIỀU NƠI (ĐỐI CHIẾU 05-1 ỦY QUYỀN QT & 05-2 KHẤU TRỪ 10%)
# =============================================================================
@dataclass
class MultiIncomeRecord:
    mst_nnt: str
    cccd: str
    ho_ten: str
    mst_tcct: str
    ten_tcct: str
    loai_bk: str        # "05-1", "05-2", hoặc ""
    year: Optional[int]
    tnct: float
    thue_kt: float
    source_file: str
    has_amount_col: bool = True


def _infer_bk_from_text(txt: str) -> str:
    u = (txt or "").upper()
    if "02/QTT" in u or "02-QTT" in u or "02_QTT" in u:
        return "02-QTT"
    if "05-1" in u or "05_1" in u or ("05/BK-QTT" in u and "1" in u) or "LŨY TIẾN" in u or "LUY TIEN" in u:
        return "05-1"
    if "05-2" in u or "05_2" in u or "TOÀN PHẦN" in u or "TOAN PHAN" in u or "10%" in u or "VÃNG LAI" in u:
        return "05-2"
    return u.strip()


def parse_multi_income_files(paths: Sequence[str]) -> List[MultiIncomeRecord]:
    records: List[MultiIncomeRecord] = []
    for fp in _collect_tabular_paths(paths):
        try:
            sheets_map = read_tabular_sheets(fp)
        except Exception:
            continue
        if not sheets_map:
            continue

        for sname, raw_rows in sheets_map.items():
            if not raw_rows:
                continue

            hdr_idx: Optional[int] = None
            data_start_idx: int = 0
            cmap: Dict[str, int] = {}
            for idx, row in enumerate(raw_rows[:35]):
                cells_combined, d_start = _combine_header_rows(raw_rows, idx)
                has_mst = any(
                    k in c
                    for c in cells_combined
                    for k in ("mst", "mã số thuế", "mã st", "số định danh", "cccd", "cmnd", "tin")
                )
                has_inc = any(
                    k in c
                    for c in cells_combined
                    for k in (
                        "thu nhập", "tnct", "chi trả", "tổ chức", "khấu trừ", "bảng kê",
                        "05-1", "05-2", "cqct", "tcct", "đvct", "đơn vị", "cơ quan",
                        "họ và tên", "họ tên", "tên cá nhân", "tên nnt", "tên người nộp thuế",
                        "số nơi", "nhiều nơi", "cqt", "quyết toán",
                    )
                )
                if has_mst and has_inc:
                    hdr_idx = idx
                    data_start_idx = d_start
                    unassigned_mst_cols: List[int] = []
                    tnct_cols: List[Tuple[int, int]] = []     # (score, col_idx)
                    thue_kt_cols: List[Tuple[int, int]] = []  # (score, col_idx)
                    for ci, h in enumerate(cells_combined):
                        # 1. Cột Tổng Thu nhập chịu thuế (ưu tiên điểm cao nhất, hỗ trợ cả file có 2 cột TNCT cho 05-1 & 05-2)
                        _tnct_forbidden = (
                            "khấu trừ", "giảm trừ", "miễn thuế", "miễn giảm", "tính thuế",
                            "mst", "mã số thuế", "tổ chức", "cá nhân", "đơn vị", "cơ quan", "cqt",
                            "trả thu nhập", "chi trả", "loại", "mã ", "tên", "ngày",
                            "số nơi", "số lượng", "số lần", "số nguồn", "số đơn vị", "số tổ chức", "số cơ quan", "số tờ khai",
                            "nhiều nơi", "danh sách", "nguồn", "điều chuyển", "hiệp định", "hợp đồng dầu", "trong kỳ",
                            "stt", "thứ tự", "năm", "kỳ", "tháng", "phòng", "cán bộ", "trạng thái", "điện thoại", "địa chỉ", "cccd", "cmnd",
                        )
                        if len(h) <= 65 and not h.startswith("mã") and not any(f in h for f in _tnct_forbidden):
                            tnct_sc = -1
                            if any(k in h for k in ("tổng thu nhập chịu thuế", "tổng tnct", "tổng số tnct")):
                                tnct_sc = 100
                            elif "thu nhập chịu thuế" in h:
                                tnct_sc = 80
                            elif h in ("tổng thu nhập", "tnct", "số tiền thu nhập"):
                                tnct_sc = 50
                            if tnct_sc > 0:
                                tnct_cols.append((tnct_sc, ci))

                        # 2. Cột Tổng số thuế TNCN đã khấu trừ (hỗ trợ cả mẫu TMS 43 cột có 2 cột trùng tên ở col 23 & col 31, và cột 'Thuế TNCN')
                        if len(h) <= 65 and not any(
                            x in h for x in (
                                "thu nhập", "tnct", "điều chuyển", "stt", "thứ tự", "năm", "ngày",
                                "cqt", "mst", "tên", "tính thuế", "giảm trừ", "miễn thuế",
                            )
                        ):
                            kt_sc = -1
                            if any(k in h for k in ("tổng số thuế tncn đã khấu trừ", "tổng thuế tncn đã khấu trừ", "tổng số thuế đã khấu trừ", "tổng thuế đã khấu trừ")):
                                kt_sc = 100
                            elif any(k in h for k in ("số thuế tncn đã khấu trừ", "thuế tncn đã khấu trừ", "số thuế đã khấu trừ", "thuế đã khấu trừ")):
                                kt_sc = 80
                            elif any(k in h for k in ("số thuế khấu trừ", "thuế khấu trừ", "số thuế kt")):
                                kt_sc = 50
                            elif any(k in h for k in ("số thuế tncn", "thuế tncn", "thue tncn", "số thuế đã nộp", "thuế đã nộp")):
                                kt_sc = 40
                            if kt_sc > 0:
                                thue_kt_cols.append((kt_sc, ci))

                        # 3. Các cột định danh & thông tin khác
                        # Cột MST cơ quan chi trả (CHÚ Ý: loại trừ các cột phụ như 'CQT quản lý của MST CQ chi trả', 'Trạng thái MST CQ chi trả'...)
                        _is_meta_col = any(m in h for m in ("cqt quản lý", "tên cqt", "phòng ban", "cán bộ", "trạng thái", "tên mst", "tên tổ chức", "tên đơn vị", "tên cơ quan"))
                        if not _is_meta_col and any(k in h for k in (
                            "mst cq chi trả", "mst cơ quan chi trả", "mã số thuế cq chi trả",
                            "mst tổ chức", "mã số thuế tổ chức", "mst đơn vị", "mã số thuế đơn vị",
                            "mst chi trả", "mã số thuế chi trả", "mst cơ quan", "mã số thuế cơ quan",
                            "mst tcct", "mst_tcct", "mst cqct", "mã số thuế cqct", "mst_cqct",
                            "mst đvct", "mst dvct", "mst cty", "mst công ty", "mst doanh nghiệp", "mst dn",
                            "tin tổ chức", "tin cqct", "tổ chức chi trả mst", "đơn vị chi trả mst",
                            "tổ chức, cá nhân trả thu nhập", "trả thu nhập",
                        )) and ("mst" in h or "mã số thuế" in h or "tin" in h):
                            cmap.setdefault("mst_tcct", ci)
                        elif any(k in h for k in (
                            "tên mst cq chi trả", "tên cq chi trả", "tên cơ quan chi trả",
                            "tên tổ chức", "tên đơn vị", "tên cơ quan", "nơi chi trả",
                            "tên tcct", "tên cqct", "tên đvct", "đơn vị chi trả",
                            "tổ chức chi trả", "tên công ty", "tên doanh nghiệp",
                            "tên tổ chức, cá nhân trả thu nhập",
                        )) and "cqt" not in h:
                            cmap.setdefault("ten_tcct", ci)
                        elif not _is_meta_col and (
                            any(k in h for k in (
                                "mst cá nhân", "mã số thuế cá nhân", "mst nnt", "mã số thuế nnt",
                                "mst người nộp thuế", "mã số thuế người nộp thuế", "mst_nnt",
                                "mst cn", "mã số thuế cn", "mst người lao động", "mst nld",
                                "cá nhân mst", "người nộp thuế mst", "tin cá nhân",
                            )) or h in ("mst", "mã số thuế", "mã st", "số mst", "tin")
                        ):
                            cmap.setdefault("mst_nnt", ci)
                        elif any(k in h for k in ("cccd", "cmnd", "định danh", "số giấy tờ", "giấy tờ tùy thân", "hộ chiếu", "passport")):
                            cmap.setdefault("cccd", ci)
                        elif any(k in h for k in ("họ và tên", "họ tên", "tên cá nhân", "tên nnt", "tên người nộp thuế", "tên người lao động")):
                            cmap.setdefault("ho_ten", ci)
                        elif any(k in h for k in ("nguồn dữ liệu", "bảng kê", "mẫu bk", "loại bk", "mẫu tk", "loại thu nhập", "biểu thuế", "phụ lục", "loại tờ khai")):
                            cmap.setdefault("loai_bk", ci)
                        elif h in ("năm", "năm tính thuế", "năm quyết toán", "kỳ tính thuế", "kỳ quyết toán", "kỳ kk", "kỳ kê khai"):
                            cmap.setdefault("nam", ci)
                        elif not _is_meta_col and ("mst" in h or "mã số thuế" in h) and ci != cmap.get("mst_tcct"):
                            unassigned_mst_cols.append(ci)

                    if tnct_cols:
                        max_tnct_sc = max(sc for sc, _ in tnct_cols)
                        top_tnct_cols = [ci for sc, ci in tnct_cols if sc == max_tnct_sc]
                        cmap["tnct"] = top_tnct_cols[0]
                        if len(top_tnct_cols) >= 2:
                            cmap["tnct_alt"] = top_tnct_cols[1]

                    if thue_kt_cols:
                        max_kt_sc = max(sc for sc, _ in thue_kt_cols)
                        top_kt_cols = [ci for sc, ci in thue_kt_cols if sc == max_kt_sc]
                        cmap["thue_kt"] = top_kt_cols[0]
                        if len(top_kt_cols) >= 2:
                            cmap["thue_kt_alt"] = top_kt_cols[1]

                    # Fallback an toàn: nếu chưa bắt được mst_nnt nhưng còn cột chứa 'mst'/'mã số thuế' khác mst_tcct
                    if "mst_nnt" not in cmap and unassigned_mst_cols:
                        cmap["mst_nnt"] = unassigned_mst_cols[0]
                    break

            if hdr_idx is None:
                continue

            # Tự dò độ lệch (0..3 ô) giữa dòng tiêu đề và dòng dữ liệu (xử lý file TMS kết xuất HTML có colspan)
            id_check_keys = [k for k in ("mst_nnt", "mst_tcct", "cccd") if k in cmap]
            if id_check_keys:
                sample_rows = [r for r in raw_rows[data_start_idx:data_start_idx + 80] if any(_clean_text(c) for c in r)]
                if sample_rows:
                    shift_scores: Dict[int, int] = {}
                    for s_off in range(0, 4):
                        sc = 0
                        for sr in sample_rows:
                            for ck in id_check_keys:
                                idx_chk = cmap[ck] + s_off
                                if 0 <= idx_chk < len(sr):
                                    t_val = _clean_text(sr[idx_chk]).replace("-", "")
                                    if t_val and re.fullmatch(r"\d{9,14}", t_val):
                                        sc += 1
                        shift_scores[s_off] = sc
                    best_shift = max(shift_scores, key=lambda s_off: (shift_scores[s_off], -s_off))
                    if best_shift > 0 and shift_scores[best_shift] > shift_scores[0]:
                        base_col = min(cmap[ck] for ck in id_check_keys)
                        for k_c in list(cmap):
                            if cmap[k_c] >= base_col:
                                cmap[k_c] += best_shift

            sheet_default_year = _extract_sheet_default_year(raw_rows, sname, fp, hdr_idx)
            sheet_default_bk = _infer_bk_from_text(f"{sname} {os.path.basename(fp)}")
            if sheet_default_bk not in ("05-1", "05-2"):
                sheet_default_bk = ""

            has_tnct_col = "tnct" in cmap

            def _g(row: Sequence[Any], k: str) -> Any:
                ci = cmap.get(k)
                return row[ci] if (ci is not None and ci < len(row)) else None

            def _cell_has_number(val: Any) -> bool:
                if val is None or isinstance(val, bool):
                    return False
                if isinstance(val, (int, float)):
                    return True
                s_v = _clean_text(val)
                return bool(s_v and any(ch.isdigit() for ch in s_v))

            # Kiểm tra thực tế cột tiền của sheet: nếu không có cột TNCT hoặc toàn bộ ô cột TNCT đều để trống -> đánh dấu bảng KHÔNG có số tiền!
            sheet_has_any_tnct_num = False
            if has_tnct_col:
                for r_chk in raw_rows[data_start_idx:]:
                    if _cell_has_number(_g(r_chk, "tnct")) or (
                        "tnct_alt" in cmap and _cell_has_number(_g(r_chk, "tnct_alt"))
                    ):
                        sheet_has_any_tnct_num = True
                        break

            for row in raw_rows[data_start_idx:]:
                mst_nnt = clean_mst(_g(row, "mst_nnt"))
                cccd = _clean_id(_g(row, "cccd"))
                ho_ten = _clean_text(_g(row, "ho_ten"))
                if not mst_nnt and not cccd and not ho_ten:
                    continue
                if "TỔNG CỘNG" in (ho_ten + " " + _clean_text(row[0] if row else "")).upper():
                    continue
                bk_raw = _clean_text(_g(row, "loai_bk"))
                loai_bk = _infer_bk_from_text(bk_raw) if bk_raw else sheet_default_bk
                if loai_bk == "02-QTT":
                    # Tờ khai 02/QTT-TNCN là cá nhân tự quyết toán tổng hợp, không phải tổ chức chi trả thu nhập mới
                    continue
                row_yr = _extract_year_text(_clean_text(_g(row, "nam"))) or sheet_default_year
                raw_tnct_cell = _g(row, "tnct") if sheet_has_any_tnct_num else None
                tnct_val = _to_float(raw_tnct_cell) if (sheet_has_any_tnct_num and _cell_has_number(raw_tnct_cell)) else 0.0
                row_has_amt = bool(sheet_has_any_tnct_num and _cell_has_number(raw_tnct_cell))
                if tnct_val == 0.0 and sheet_has_any_tnct_num and "tnct_alt" in cmap:
                    alt_cell = _g(row, "tnct_alt")
                    if _cell_has_number(alt_cell):
                        tnct_val = _to_float(alt_cell)
                        row_has_amt = True
                has_kt_cell = bool("thue_kt" in cmap and _cell_has_number(_g(row, "thue_kt"))) or bool(
                    "thue_kt_alt" in cmap and _cell_has_number(_g(row, "thue_kt_alt"))
                )
                if not row_has_amt and sheet_has_any_tnct_num and has_kt_cell:
                    row_has_amt = True
                thue_kt_val = _to_float(_g(row, "thue_kt")) if row_has_amt and "thue_kt" in cmap else 0.0
                if thue_kt_val == 0.0 and row_has_amt and "thue_kt_alt" in cmap:
                    thue_kt_val = _to_float(_g(row, "thue_kt_alt"))
                records.append(
                    MultiIncomeRecord(
                        mst_nnt=mst_nnt,
                        cccd=cccd,
                        ho_ten=ho_ten,
                        mst_tcct=clean_mst(_g(row, "mst_tcct")),
                        ten_tcct=_clean_text(_g(row, "ten_tcct")),
                        loai_bk=loai_bk,
                        year=row_yr,
                        tnct=tnct_val,
                        thue_kt=thue_kt_val,
                        source_file=f"{os.path.basename(fp)}[{sname}]",
                        has_amount_col=row_has_amt,
                    )
                )
    return records


def evaluate_multi_income_for_person(
    mst_nnt: str,
    cccd: str,
    company_mst: str,
    tax_year: Optional[int],
    all_records: Sequence[MultiIncomeRecord],
) -> List[MultiIncomeRecord]:
    """Lấy tất cả dòng thu nhập tại NƠI KHÁC (khác company_mst) của cùng 1 cá nhân ĐÚNG năm tax_year (không cộng gộp các năm!)."""
    c_mst = clean_mst(mst_nnt)
    c_id = _clean_id(cccd)
    comp = clean_mst(company_mst)
    has_dated_records = any(r.year is not None for r in all_records)
    matched: List[MultiIncomeRecord] = []
    seen_exact = set()
    for rec in all_records:
        if tax_year:
            if has_dated_records:
                if rec.year != tax_year:
                    continue
            elif rec.year is not None and rec.year != tax_year:
                continue
        id_match = (
            _ids_equal(c_mst, rec.mst_nnt)
            or _ids_equal(c_id, rec.cccd)
            or _ids_equal(c_mst, rec.cccd)
            or _ids_equal(c_id, rec.mst_nnt)
        )
        if not id_match:
            continue
        # Loại trừ chính công ty đang kiểm tra (nếu file có MST tổ chức chi trả)
        if comp and rec.mst_tcct and _ids_equal(rec.mst_tcct, comp):
            continue
        dedup_key = (rec.mst_tcct, rec.ten_tcct.lower(), rec.loai_bk, rec.year, round(rec.tnct), round(rec.thue_kt))
        if dedup_key in seen_exact:
            continue
        seen_exact.add(dedup_key)
        matched.append(rec)
    return matched


# =============================================================================
# 2. DANH BẠ NGƯỜI PHỤ THUỘC (CẢNH BÁO NPT LÀ HỘ KINH DOANH HOẠT ĐỘNG)
# =============================================================================
@dataclass
class NptDirectoryRecord:
    mst: str
    cccd: str
    ho_ten: str
    loai_nnt: str
    trang_thai: str
    is_hkd: bool
    is_active: bool
    ngay_bd: Optional[datetime.date]
    ngay_kt: Optional[datetime.date]
    source_file: str
    is_incomplete_close: bool = False


def _looks_like_hkd(loai_nnt: str, trang_thai: str, raw_line: str) -> bool:
    txt = f"{loai_nnt} {trang_thai} {raw_line}".lower()
    hkd_keys = (
        "hộ kinh doanh", "ho kinh doanh", "hkd",
        "cá nhân kinh doanh", "ca nhan kinh doanh", "cnkd",
        "hộ gia đình kinh doanh", "chủ hộ kinh doanh", "kinh doanh cá thể",
        "hộ kd", "cá nhân kd",
    )
    return any(k in txt for k in hkd_keys)


def _looks_like_incomplete_close(trang_thai: str) -> bool:
    tl = trang_thai.lower()
    return any(
        k in tl
        for k in (
            "chưa hoàn thành",
            "chua hoan thanh",
            "chờ đóng",
            "cho dong",
            "đang làm thủ tục",
            "mã 03",
            "03 -",
        )
    )


def _looks_like_inactive(trang_thai: str) -> bool:
    if _looks_like_incomplete_close(trang_thai):
        return False
    tl = trang_thai.lower()
    return any(k in tl for k in ("đã đóng", "ngừng hoạt động", "chấm dứt", "giải thể", "hủy", "mã 01", "01 -"))


def parse_npt_directory_files(paths: Sequence[str]) -> List[NptDirectoryRecord]:
    records: List[NptDirectoryRecord] = []
    for fp in _collect_tabular_paths(paths):
        try:
            sheets_map = read_tabular_sheets(fp)
        except Exception:
            continue
        if not sheets_map:
            continue

        for sname, raw_rows in sheets_map.items():
            if not raw_rows:
                continue

            hdr_idx: Optional[int] = None
            data_start_idx: int = 0
            cmap: Dict[str, int] = {}
            for idx, row in enumerate(raw_rows[:35]):
                cells, d_start = _combine_header_rows(raw_rows, idx)
                has_id = any("mst" in c or "mã số thuế" in c or "cccd" in c or "cmnd" in c or "định danh" in c for c in cells)
                has_dir = any(
                    k in c
                    for c in cells
                    for k in ("trạng thái", "tình trạng", "loại nnt", "loại hình", "hộ kinh doanh", "ngành nghề", "danh bạ", "ngày cấp")
                )
                if has_id and has_dir:
                    hdr_idx = idx
                    data_start_idx = d_start
                    for ci, h in enumerate(cells):
                        if any(k in h for k in ("mst npt", "mst", "mã số thuế")):
                            cmap.setdefault("mst", ci)
                        elif any(k in h for k in ("cccd", "cmnd", "định danh", "số giấy tờ")):
                            cmap.setdefault("cccd", ci)
                        elif any(k in h for k in ("họ tên", "họ và tên", "tên npt", "tên nnt", "tên người")):
                            cmap.setdefault("ho_ten", ci)
                        elif any(k in h for k in ("loại nnt", "loại hình", "đối tượng", "phân loại", "ngành nghề", "hình thức")):
                            cmap.setdefault("loai_nnt", ci)
                        elif any(k in h for k in ("trạng thái", "tình trạng")):
                            cmap.setdefault("trang_thai", ci)
                        elif any(k in h for k in ("ngày cấp", "ngày bắt đầu", "ngày hoạt động", "từ ngày", "ngày tạo")):
                            cmap.setdefault("ngay_bd", ci)
                        elif any(k in h for k in ("ngày đóng", "ngày chấm dứt", "ngày ngừng", "đến ngày", "ngày khóa", "ngày hết hiệu lực", "ngày thay đổi")):
                            cmap.setdefault("ngay_kt", ci)
                    break

            if hdr_idx is None:
                continue

            def _g(row: Sequence[Any], k: str) -> Any:
                ci = cmap.get(k)
                return row[ci] if (ci is not None and ci < len(row)) else None

            for row in raw_rows[data_start_idx:]:
                mst = clean_mst(_g(row, "mst"))
                cccd = _clean_id(_g(row, "cccd"))
                ho_ten = _clean_text(_g(row, "ho_ten"))
                if not mst and not cccd and not ho_ten:
                    continue
                loai = _clean_text(_g(row, "loai_nnt"))
                tt = _clean_text(_g(row, "trang_thai"))
                raw_line = " ".join(_clean_text(x) for x in row if x is not None)
                ngay_bd = _parse_date_any(_g(row, "ngay_bd"))
                ngay_kt = _parse_date_any(_g(row, "ngay_kt"))
                is_hkd = _looks_like_hkd(loai, tt, raw_line)
                is_inc_close = _looks_like_incomplete_close(tt)
                is_active = not _looks_like_inactive(tt)
                records.append(
                    NptDirectoryRecord(
                        mst=mst,
                        cccd=cccd,
                        ho_ten=ho_ten,
                        loai_nnt=loai,
                        trang_thai=tt,
                        is_hkd=is_hkd,
                        is_active=is_active,
                        ngay_bd=ngay_bd,
                        ngay_kt=ngay_kt,
                        source_file=f"{os.path.basename(fp)}[{sname}]",
                        is_incomplete_close=is_inc_close,
                    )
                )
    return records


def evaluate_npt_hkd_in_period(
    mst_npt: str,
    so_gt: str,
    decl_from: Optional[Tuple[int, int]],
    decl_to: Optional[Tuple[int, int]],
    dir_records: Sequence[NptDirectoryRecord],
) -> Tuple[bool, int, str]:
    """
    Kiểm tra NPT có phải là Hộ kinh doanh hoạt động trong khoảng thời gian giảm trừ [decl_from..decl_to].
    Trả về (is_violation, excluded_months, message):
    - excluded_months = -1 nếu phải loại 100% (chưa hoàn thành đóng MST, hoặc không xác định được ngày đóng/kỳ ĐK).
    - excluded_months > 0 nếu chỉ loại đúng số tháng HKD hoạt động giao thoa (VD: đóng mã 08/2017 -> loại 8 tháng 01-08/2017, giữ 09-12/2017).
    """
    m_npt = clean_mst(mst_npt)
    g_npt = _clean_id(so_gt)
    has_valid_doc = bool(g_npt and len(re.sub(r"\W", "", g_npt)) >= 8)
    if not m_npt and not has_valid_doc:
        return False, 0, "Không có MST NPT (không đối chiếu được)"
    d_start = ym_idx(decl_from) if decl_from else None
    d_end = ym_idx(decl_to) if decl_to else None

    for rec in dir_records:
        if not rec.is_hkd:
            continue
        if not ((m_npt and rec.mst == m_npt) or (has_valid_doc and rec.cccd == g_npt)):
            continue

        # 1. Chưa hoàn thành thủ tục đóng MST -> luôn không hợp lệ (loại 100%)
        if rec.is_incomplete_close:
            st_info = rec.trang_thai or "Chưa hoàn thành thủ tục đóng MST"
            return True, -1, f"KHÔNG HỢP LỆ: NPT LÀ HKD ({st_info})"

        # 2. Đã đóng MST nhưng không rõ ngày đóng -> cảnh báo kiểm tra ngày ngừng, loại 100%
        hkd_s = ym_idx((rec.ngay_bd.year, rec.ngay_bd.month)) if rec.ngay_bd else None
        hkd_e = ym_idx((rec.ngay_kt.year, rec.ngay_kt.month)) if rec.ngay_kt else None
        if not rec.is_active and hkd_e is None:
            return True, -1, f"CẦN KT: NPT từng là HKD ({rec.trang_thai or 'đã đóng'}) - KT ngày ngừng HĐ"

        # 3. Tính chính xác số tháng giao thoa giữa [d_start..d_end] và [hkd_s..hkd_e]
        if d_start is not None and d_end is not None:
            if hkd_s is not None and hkd_s > d_end:
                continue
            if hkd_e is not None and hkd_e < d_start:
                continue
            ov_s = max(d_start, hkd_s) if hkd_s is not None else d_start
            ov_e = min(d_end, hkd_e) if hkd_e is not None else d_end
            if ov_s <= ov_e:
                excl_mo = ov_e - ov_s + 1
                total_mo = d_end - d_start + 1
                st_info = rec.trang_thai or "Đang hoạt động"
                if excl_mo < total_mo and hkd_e is not None and rec.ngay_kt is not None:
                    return (
                        True,
                        excl_mo,
                        f"LOẠI {excl_mo}/{total_mo} THÁNG: NPT là HKD đến {rec.ngay_kt:%m/%Y} ({st_info})",
                    )
                return True, -1, f"KHÔNG HỢP LỆ: NPT LÀ HỘ KINH DOANH ({st_info})"
        else:
            st_info = rec.trang_thai or "Đang hoạt động"
            return True, -1, f"KHÔNG HỢP LỆ: NPT LÀ HỘ KINH DOANH ({st_info})"

    if not m_npt:
        return False, 0, "Không có MST NPT (không đối chiếu được)"
    return False, 0, "Hợp lệ"


def check_npt_hkd_in_period(
    mst_npt: str,
    so_gt: str,
    decl_from: Optional[Tuple[int, int]],
    decl_to: Optional[Tuple[int, int]],
    dir_records: Sequence[NptDirectoryRecord],
) -> Tuple[bool, str]:
    """Wrapper giữ tương thích ngược: trả về (is_violation, message)."""
    is_err, _, msg = evaluate_npt_hkd_in_period(mst_npt, so_gt, decl_from, decl_to, dir_records)
    return is_err, msg


# =============================================================================
# 3. DANH SÁCH NGƯỜI PHỤ THUỘC CÓ THU NHẬP (CẢNH BÁO VƯỢT NGƯỠNG GIẢM TRỪ)
# =============================================================================
@dataclass
class NptIncomeRecord:
    mst_npt: str
    cccd: str
    ho_ten: str
    year: Optional[int]
    tong_tn: float
    noi_chi_tra: str
    source_file: str


def parse_npt_income_files(paths: Sequence[str]) -> List[NptIncomeRecord]:
    records: List[NptIncomeRecord] = []
    for fp in _collect_tabular_paths(paths):
        try:
            sheets_map = read_tabular_sheets(fp)
        except Exception:
            continue
        if not sheets_map:
            continue

        for sname, raw_rows in sheets_map.items():
            if not raw_rows:
                continue

            hdr_idx: Optional[int] = None
            data_start_idx: int = 0
            cmap: Dict[str, int] = {}
            for idx, row in enumerate(raw_rows[:35]):
                cells, d_start = _combine_header_rows(raw_rows, idx)
                has_id = any("mst" in c or "mã số thuế" in c or "cccd" in c or "cmnd" in c or "định danh" in c for c in cells)
                has_inc = any(k in c for c in cells for k in ("thu nhập", "tnct", "doanh thu", "số tiền"))
                if has_id and has_inc:
                    hdr_idx = idx
                    data_start_idx = d_start
                    for ci, h in enumerate(cells):
                        if any(k in h for k in ("mst npt", "mst người phụ thuộc")) or (h in ("mst", "mã số thuế") and "mst_npt" not in cmap):
                            cmap["mst_npt"] = ci
                        elif any(k in h for k in ("cccd", "cmnd", "định danh", "số giấy tờ")):
                            cmap.setdefault("cccd", ci)
                        elif any(k in h for k in ("tên npt", "họ tên npt", "họ và tên", "họ tên")):
                            cmap.setdefault("ho_ten", ci)
                        elif any(k in h for k in ("năm", "kỳ tính thuế", "kỳ quyết toán")):
                            cmap.setdefault("nam", ci)
                        elif any(k in h for k in ("tổng tnct", "thu nhập chịu thuế", "tổng thu nhập", "thu nhập", "doanh thu", "số tiền")):
                            cmap.setdefault("tong_tn", ci)
                        elif any(k in h for k in ("đơn vị", "tổ chức", "nơi chi trả")):
                            cmap.setdefault("noi_chi_tra", ci)
                    break

            if hdr_idx is None:
                continue

            sheet_default_year = _extract_sheet_default_year(raw_rows, sname, fp, hdr_idx)

            def _g(row: Sequence[Any], k: str) -> Any:
                ci = cmap.get(k)
                return row[ci] if (ci is not None and ci < len(row)) else None

            for row in raw_rows[data_start_idx:]:
                mst = clean_mst(_g(row, "mst_npt"))
                cccd = _clean_id(_g(row, "cccd"))
                ho_ten = _clean_text(_g(row, "ho_ten"))
                if not mst and not cccd and not ho_ten:
                    continue
                if "TỔNG CỘNG" in (ho_ten + " " + _clean_text(row[0] if row else "")).upper():
                    continue
                row_yr = _extract_year_text(_clean_text(_g(row, "nam"))) or sheet_default_year
                records.append(
                    NptIncomeRecord(
                        mst_npt=mst,
                        cccd=cccd,
                        ho_ten=ho_ten,
                        year=row_yr,
                        tong_tn=_to_float(_g(row, "tong_tn")),
                        noi_chi_tra=_clean_text(_g(row, "noi_chi_tra")),
                        source_file=f"{os.path.basename(fp)}[{sname}]",
                    )
                )
    return records


def check_npt_income_threshold(
    mst_npt: str,
    so_gt: str,
    tax_year: Optional[int],
    income_records: Sequence[NptIncomeRecord],
) -> Tuple[bool, float, str]:
    """
    Kiểm tra tổng thu nhập trong năm của NPT so với ngưỡng quy định:
    - Năm <= 2025: 1.000.000 đ/tháng (12.000.000 đ/năm) — TT 111/2013.
    - Từ năm 2026: 3.000.000 đ/tháng (36.000.000 đ/năm) — Luật 109/2025/QH15.
    Trả về (is_violation, total_income, message).
    """
    m_npt = clean_mst(mst_npt)
    g_npt = _clean_id(so_gt)
    has_valid_doc = bool(g_npt and len(re.sub(r"\W", "", g_npt)) >= 8)
    if not m_npt and not has_valid_doc:
        return False, 0.0, "Không có MST NPT (không đối chiếu được)"
    yr = tax_year or 2024
    annual_limit = 36_000_000.0 if yr >= 2026 else 12_000_000.0

    total_inc = 0.0
    has_dated_inc = any(r.year is not None for r in income_records)
    for rec in income_records:
        if tax_year:
            if has_dated_inc:
                if rec.year != tax_year:
                    continue
            elif rec.year is not None and rec.year != tax_year:
                continue
        if (m_npt and _ids_equal(m_npt, rec.mst_npt)) or (has_valid_doc and _ids_equal(g_npt, rec.cccd)):
            total_inc += rec.tong_tn

    if total_inc > annual_limit:
        return True, total_inc, f"KHÔNG ĐỦ ĐK GIẢM TRỪ: NPT CÓ TN {total_inc:,.0f} đ (> {annual_limit:,.0f} đ/năm)"
    if not m_npt:
        return False, total_inc, "Không có MST NPT (không đối chiếu được)"
    if total_inc <= 0:
        return False, 0.0, "Không phát sinh TN"
    return False, total_inc, f"Có TN {total_inc:,.0f} đ (≤ ngưỡng {annual_limit:,.0f} đ/năm)"
