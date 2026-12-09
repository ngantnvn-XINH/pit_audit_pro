# -*- coding: utf-8 -*-
"""
Động cơ đối chiếu Người phụ thuộc (05-3 vs File kết xuất TMS) cho phần mềm pit_audit_pro:
1. Đọc file TMS (.xlsx / .csv) định dạng 'HIỂN THỊ DANH SÁCH ĐỘNG' (xử lý \xa0, 2 cột 'Tháng', hợp nhất lịch sử báo tăng/giảm).
2. Kiểm tra ĐỘ TUỔI Người phụ thuộc theo Điểm d Khoản 1 Điều 9 TT 111/2013/TT-BTC & Bộ luật Lao động 2019 (NĐ 135/2020/NĐ-CP):
   - Con: <18t (hợp lệ), 18-22t (KT thẻ SV/đang học), >22t (rủi ro cao), khai trước tháng sinh.
   - Cha/Mẹ, Vợ/Chồng, Khác: đối chiếu lộ trình tuổi nghỉ hưu theo từng năm (trước 2021: Nam 60/Nữ 55; từ 2021 tăng dần).
3. Kiểm tra TRÙNG ĐĂNG KÝ NPT đa chiều:
   - Trùng trong cùng 1 NNT trên 05-3 (kê khai lặp có tháng giao nhau).
   - Trùng giữa >= 2 NNT khác nhau trên 05-3 (theo MST NPT, CCCD/CMND, hoặc Họ tên + Ngày sinh).
   - Trùng đăng ký với NNT khác có thời gian giao nhau trên hệ thống TMS.
"""

from __future__ import annotations

import csv
import datetime
import os
import re
import unicodedata
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import openpyxl

from tabular_reader import read_first_sheet_rows, read_tabular_sheets
from xml_05qtt_parser import Row053, clean_mst


def _clean_text(val: Any) -> str:
    if val is None:
        return ""
    # Chuẩn hóa Unicode NFC: file TMS có tiêu đề/tên ở dạng tổ hợp (NFD) làm so khớp tiếng Việt thất bại
    s = unicodedata.normalize("NFC", str(val))
    return re.sub(r"\s+", " ", s.replace("\xa0", " ").replace("\u200b", "")).strip()


def _clean_id(val: Any) -> str:
    s = _clean_text(val)
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s.replace(" ", "").upper()


def _mst_keys(mst: str) -> List[str]:
    c = clean_mst(mst)
    if not c:
        return []
    keys = [c]
    no_z = c.lstrip("0")
    if no_z and no_z != c:
        keys.append(no_z)
    return keys


def _is_same_mst(a: str, b: str) -> bool:
    ca = clean_mst(a)
    cb = clean_mst(b)
    if not ca or not cb:
        return False
    if ca == cb:
        return True
    if ca.lstrip("0") == cb.lstrip("0"):
        return True
    return False


def _norm_no_zero(val: str) -> str:
    c = _clean_id(val)
    return c.lstrip("0") or c


def _norm_name(val: str) -> str:
    return re.sub(r"\s+", " ", _clean_text(val).lower()).strip()


def parse_ym(val: Any, default_year: Optional[int] = None) -> Optional[Tuple[int, int]]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (datetime.date, datetime.datetime)):
        return (val.year, val.month)
    s = _clean_text(val)
    if not s:
        return None
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    # Bỏ tiền tố 'Tháng ', 'T' nếu có (VD: 'Tháng 02/2016', 'T2/2016')
    s_clean = re.sub(r"^(?:tháng|thang|t)\s*", "", s, flags=re.IGNORECASE).strip()
    if not s_clean or s_clean.replace("/", "").replace("-", "").replace(".", "").strip("0") == "":
        return None

    m1 = re.fullmatch(r"(\d{1,2})[/.\-](\d{4})", s_clean)
    if m1:
        mo, yr = int(m1.group(1)), int(m1.group(2))
        if 1 <= mo <= 12 and 1990 <= yr <= 2100:
            return (yr, mo)
    m2 = re.fullmatch(r"(\d{4})[/.\-](\d{1,2})", s_clean)
    if m2:
        yr, mo = int(m2.group(1)), int(m2.group(2))
        if 1 <= mo <= 12 and 1990 <= yr <= 2100:
            return (yr, mo)
    # Hỗ trợ chuỗi ngày đầy đủ dd/mm/yyyy hoặc yyyy-mm-dd
    d_full = parse_date_flexible(s_clean)
    if d_full is not None and 1990 <= d_full.year <= 2100:
        return (d_full.year, d_full.month)

    digits = re.sub(r"\D", "", s_clean)
    if len(digits) == 5:
        mo, yr = int(digits[0]), int(digits[1:])
        if 1 <= mo <= 9 and 1990 <= yr <= 2100:
            return (yr, mo)
    elif len(digits) == 6:
        mo1, yr1 = int(digits[:2]), int(digits[2:])
        if 1 <= mo1 <= 12 and 1990 <= yr1 <= 2100:
            return (yr1, mo1)
        yr2, mo2 = int(digits[:4]), int(digits[4:])
        if 1990 <= yr2 <= 2100 and 1 <= mo2 <= 12:
            return (yr2, mo2)
    elif default_year is not None and s_clean.isdigit() and 1 <= int(s_clean) <= 12:
        return (default_year, int(s_clean))
    return None


def resolve_053_interval_in_year(
    tu_raw: Any,
    den_raw: Any,
    tax_year: int,
) -> Tuple[Optional[Tuple[int, int]], Optional[Tuple[int, int]], int]:
    """
    Tính chính xác khoảng [Từ tháng .. Đến tháng] và số tháng giảm trừ trên 05-3 TRONG NĂM TÍNH THUẾ `tax_year` (tối đa 12 tháng):
    - Nếu 05-3 ghi ngược Từ tháng > Đến tháng (VD: 03/2016 -> 03/2013): tự động đảo lại thành 03/2013 -> 03/2016.
    - Nếu bỏ trống Đến tháng (VD: Từ tháng = 02/2016, Đến tháng = trống): tính từ 02/2016 đến 12/2016 = 11 tháng!
      (Nếu Từ tháng <= 01/2016 và Đến tháng trống -> trong năm 2016 là 01/2016..12/2016 = 12 tháng!).
    - Nếu bỏ trống Từ tháng mà có Đến tháng (VD: Đến tháng = 08/2016): tính 01/2016..08/2016 = 8 tháng.
    - Nếu cả Từ tháng và Đến tháng đều bỏ trống trên dòng 05-3 của năm đó: tính trọn năm 12 tháng (01/tax_year..12/tax_year).
    - Luôn giới hạn (clamp) trong biên [01/tax_year .. 12/tax_year].
    """
    ym_f = parse_ym(tu_raw, default_year=tax_year)
    ym_t = parse_ym(den_raw, default_year=tax_year)
    ym_f, ym_t = _normalize_ym_range(ym_f, ym_t)

    yr_s = (tax_year, 1)
    yr_e = (tax_year, 12)
    if ym_f is not None and ym_t is None:
        ym_t = yr_e
    elif ym_f is None and ym_t is not None:
        ym_f = yr_s
    elif ym_f is None and ym_t is None:
        ym_f, ym_t = yr_s, yr_e

    s_idx = max(ym_idx(yr_s), ym_idx(ym_f))
    e_idx = min(ym_idx(yr_e), ym_idx(ym_t))
    if e_idx < s_idx:
        return (None, None, 0)
    return (_idx_to_ym(s_idx), _idx_to_ym(e_idx), e_idx - s_idx + 1)


def fmt_ym(ym: Optional[Tuple[int, int]]) -> str:
    return f"{ym[1]:02d}/{ym[0]}" if ym else ""


def ym_idx(ym: Tuple[int, int]) -> int:
    return ym[0] * 12 + (ym[1] - 1)


def _idx_to_ym(idx: int) -> Tuple[int, int]:
    return (idx // 12, (idx % 12) + 1)


def _normalize_ym_range(
    f: Optional[Tuple[int, int]],
    t: Optional[Tuple[int, int]],
) -> Tuple[Optional[Tuple[int, int]], Optional[Tuple[int, int]]]:
    """Tự động đảo lại nếu file TMS bị ngược Từ tháng > Đến tháng (VD: 01/2025 -> 01/2022 thành 01/2022 -> 01/2025)."""
    if f is not None and t is not None and ym_idx(f) > ym_idx(t):
        return (t, f)
    return (f, t)


def parse_date_flexible(val: Any) -> Optional[datetime.date]:
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = _clean_text(val)
    if not s:
        return None
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _parse_dmy(val: Any) -> datetime.date:
    return parse_date_flexible(val) or datetime.date.min


def retirement_age_thresholds(tax_year: int) -> Tuple[float, float]:
    """
    Trả về (tuổi_nghỉ_hưu_Nữ, tuổi_nghỉ_hưu_Nam) theo Bộ luật Lao động 2019 (NĐ 135/2020/NĐ-CP):
    - Trước 2021: Nữ 55.0, Nam 60.0
    - Từ 2021: Nữ tăng +4 tháng/năm (đến 60 tuổi năm 2035), Nam tăng +3 tháng/năm (đến 62 tuổi năm 2028)
    """
    if tax_year <= 2020:
        return (55.0, 60.0)
    delta = tax_year - 2020
    female = min(60.0, 55.0 + (delta * 4) / 12.0)
    male = min(62.0, 60.0 + (delta * 3) / 12.0)
    return (female, male)


def evaluate_dependent_age(
    dob: Optional[datetime.date],
    quan_he: str,
    ten_npt: str,
    tax_year: int,
    decl_from: Optional[Tuple[int, int]],
) -> Tuple[Optional[int], str, bool]:
    """
    Kiểm tra độ tuổi người phụ thuộc trong năm tính thuế `tax_year`.
    Trả về: (tuổi_tính_theo_năm, thông_báo_độ_tuổi, is_age_ok)
    """
    if dob is None:
        return (None, "Thiếu ngày sinh (cần kiểm tra)", False)

    age = tax_year - dob.year
    qh_low = _clean_text(quan_he).lower()
    is_child = ("con" in qh_low) or (qh_low == "01")

    # Kiểm tra khai trước tháng sinh
    if decl_from is not None:
        if ym_idx(decl_from) < ym_idx((dob.year, dob.month)):
            return (age, f"KHAI TRƯỚC THÁNG SINH (Sinh {dob.month:02d}/{dob.year})", False)

    if is_child:
        if age < 18:
            return (age, "Hợp lệ (Con < 18 tuổi)", True)
        if age <= 22:
            return (age, "CẦN KIỂM TRA (Con 18–22 tuổi: KT thẻ SV / hồ sơ đang học)", False)
        return (age, f"RỦI RO ĐỘ TUỔI (Con {age} tuổi > 22t: KT hồ sơ học / khuyết tật)", False)

    # Cha/Mẹ, Vợ/Chồng, Khác -> kiểm tra ngưỡng tuổi nghỉ hưu theo năm
    female_ret, male_ret = retirement_age_thresholds(tax_year)
    if age >= male_ret:
        return (age, "Hợp lệ (Ngoài độ tuổi lao động)", True)
    if age < female_ret:
        return (
            age,
            f"TRONG ĐỘ TUỔI LAO ĐỘNG ({age}t < {female_ret:.1f}t: KT hồ sơ khuyết tật / mất khả năng LĐ)",
            False,
        )
    # Vùng giữa tuổi nghỉ hưu Nữ và Nam (VD 56–60t): nhận diện nhanh tên đệm 'Thị' là Nữ
    name_tokens = _norm_name(ten_npt).split()
    if "thị" in name_tokens or "thi" in name_tokens:
        return (age, "Hợp lệ (Nữ ngoài độ tuổi lao động)", True)
    return (
        age,
        f"CẦN KIỂM TRA GIỚI TÍNH ({age}t: Nữ hợp lệ, Nam còn trong tuổi LĐ < {male_ret:.1f}t)",
        False,
    )


@dataclass
class TmsNptRow:
    ngay_tao: str
    ngay_td: str
    mst_nnt: str
    ten_nnt: str
    mst_npt: str
    ten_npt: str
    trang_thai: str
    ma_tt: str
    ngay_sinh: str
    cmnd: str
    ho_chieu: str
    quan_he: str
    tu_thang: Optional[Tuple[int, int]]
    den_thang: Optional[Tuple[int, int]]
    mau_tk: str
    gks_so: str
    sort_date: datetime.date


@dataclass
class NptAuditResultRow:
    src: Row053
    decl_months: int
    age: Optional[int]
    age_status: str
    is_age_ok: bool
    dup_status: str
    is_dup: bool
    tms_from: str
    tms_to: str
    tms_status: str
    valid_months: int
    disallowed_months: int
    status: str
    is_ok: bool


_RE_MST_CELL = re.compile(r"\d{9,14}")
_RE_DATE_CELL = re.compile(r"\d{1,2}[./\-]\d{1,2}[./\-]\d{4}")


def _detect_data_shift(sample_rows: Sequence[Sequence[Any]], cmap: Dict[str, int]) -> int:
    """Dò độ lệch (0..3 ô) giữa tiêu đề và dữ liệu: chọn độ lệch làm MST NNT / MST NPT / Ngày sinh khớp mẫu nhất.
    Chỉ chuyển sang độ lệch > 0 khi tốt hơn hẳn độ lệch 0 (không phá file đã thẳng cột)."""
    checks = [(k, p) for k, p in (("mst_nnt", _RE_MST_CELL), ("mst_npt", _RE_MST_CELL), ("ngay_sinh", _RE_DATE_CELL))
              if k in cmap]
    if not checks:
        return 0

    def _txt(row: Sequence[Any], i: int) -> str:
        return _clean_text(row[i]).replace("-", "") if 0 <= i < len(row) else ""

    scores: Dict[int, int] = {}
    for s in range(0, 4):
        sc = 0
        for row in sample_rows:
            if not any(_clean_text(c) for c in row):
                continue
            for k, pat in checks:
                t = _txt(row, cmap[k] + s)
                if t and pat.fullmatch(t if pat is _RE_MST_CELL else _clean_text(row[cmap[k] + s])):
                    sc += 1
        scores[s] = sc
    best = max(scores, key=lambda s: (scores[s], -s))
    return best if best > 0 and scores[best] > scores[0] else 0


def parse_tms_npt_file(file_path: str) -> List[TmsNptRow]:
    sheets_map = read_tabular_sheets(file_path)
    out: List[TmsNptRow] = []
    found_any_header = False

    for raw_rows in sheets_map.values():
        if not raw_rows:
            continue
        hdr_idx: Optional[int] = None
        data_start_idx: int = 0
        cmap: Dict[str, int] = {}
        thang_cols: List[int] = []
        for idx, row in enumerate(raw_rows[:30]):
            cells_r1 = [_clean_text(c).lower() for c in row]
            cells = list(cells_r1)
            d_start = idx + 1
            # Hỗ trợ tiêu đề gộp 2 tầng trên file TMS NPT (VD: 'Thời gian tính giảm trừ' gộp trên 'Từ tháng' | 'Đến tháng')
            if sum(1 for c in cells_r1 if c) >= 3 and idx + 1 < len(raw_rows):
                sub_cells = [_clean_text(c).lower() for c in raw_rows[idx + 1]]
                sub_hits = sum(
                    1 for sc in sub_cells
                    if any(k in sc for k in ("từ tháng", "đến tháng", "tháng", "mst", "cmnd", "cccd", "ngày"))
                )
                has_mst_digits = any(re.fullmatch(r"\d{9,13}", sc.replace("-", "")) for sc in sub_cells if sc)
                if sub_hits >= 2 and not has_mst_digits:
                    d_start = idx + 2
                    max_len = max(len(cells_r1), len(sub_cells))
                    cells = [
                        f"{cells_r1[ci] if ci < len(cells_r1) else ''} {sub_cells[ci] if ci < len(sub_cells) else ''}".strip()
                        for ci in range(max_len)
                    ]

            if any("mst nnt" in c or "mã số thuế nnt" in c or "mst người nộp thuế" in c for c in cells) and any(
                "mst npt" in c or "mã số thuế npt" in c or "mst người phụ thuộc" in c for c in cells
            ):
                hdr_idx = idx
                data_start_idx = d_start
                for c_i, h in enumerate(cells):
                    if "ngày tạo" in h or "ngày tạo" in h:
                        cmap.setdefault("ngay_tao", c_i)
                    elif h.startswith("ngày tđ") or "ngày thay đổi" in h:
                        cmap.setdefault("ngay_td", c_i)
                    elif "mst nnt" in h or "mã số thuế nnt" in h or "mst người nộp thuế" in h:
                        cmap.setdefault("mst_nnt", c_i)
                    elif "tên nnt" in h or "họ tên nnt" in h:
                        cmap.setdefault("ten_nnt", c_i)
                    elif "mst npt" in h or "mã số thuế npt" in h or "mst người phụ thuộc" in h:
                        cmap.setdefault("mst_npt", c_i)
                    elif (
                        "tên npt" in h or "họ tên npt" in h
                        or "tên người phụ thuộc" in h
                        # File TMS gốc đặt tên NPT dưới tiêu đề 'Tên người nộp thuế' (đứng sau cột MST NPT)
                        or ("tên người nộp thuế" in h and "mst_npt" in cmap)
                    ):
                        cmap.setdefault("ten_npt", c_i)
                    elif "trạng thái npt" in h or "trạng thái" in h and "mã" not in h:
                        cmap.setdefault("trang_thai", c_i)
                    elif "ngày sinh" in h:
                        cmap.setdefault("ngay_sinh", c_i)
                    elif h in ("cmnd", "cccd", "cmnd/cccd", "số giấy tờ") or any(k in h for k in ("cmnd", "cccd")):
                        cmap.setdefault("cmnd", c_i)
                    elif "quan hệ" in h:
                        cmap.setdefault("quan_he", c_i)
                    elif (
                        h in ("tháng", "tháng", "từ", "đến")
                        or any(k in h for k in ("từ tháng", "đến tháng", "giảm trừ từ", "giảm trừ đến", "hiệu lực từ", "hiệu lực đến", "thời gian từ", "thời gian đến", "từ kỳ", "đến kỳ"))
                    ):
                        thang_cols.append(c_i)
                    elif "mẫu bk" in h or "mẫu tk" in h:
                        cmap.setdefault("mau_tk", c_i)
                    elif "hộ chiếu" in h:
                        cmap.setdefault("ho_chieu", c_i)
                    elif "gks/số" in h or "số gks" in h:
                        cmap.setdefault("gks_so", c_i)
                    elif h.startswith("mã trạng t") or "mã tt" in h:
                        cmap.setdefault("ma_tt", c_i)
                break

        if hdr_idx is None:
            continue
        found_any_header = True
        if len(thang_cols) >= 1:
            cmap["tu_thang"] = thang_cols[0]
        if len(thang_cols) >= 2:
            cmap["den_thang"] = thang_cols[1]

        # File TMS thực tế (xlsx kết xuất từ HTML có ô gộp) có dòng dữ liệu LỆCH 1-3 ô so với dòng tiêu đề
        # (VD: tiêu đề 'MST NNT' ở cột C nhưng dữ liệu nằm ở cột D). Tự dò độ lệch bằng nội dung thực của dữ liệu.
        shift = _detect_data_shift(raw_rows[data_start_idx:data_start_idx + 80], cmap)
        if shift:
            base = cmap.get("mst_nnt", 0)
            for k_c in list(cmap):
                if cmap[k_c] >= base:
                    cmap[k_c] += shift

        def _g(row: Sequence[Any], k: str) -> Any:
            i = cmap.get(k)
            return row[i] if (i is not None and i < len(row)) else None

        for row in raw_rows[data_start_idx:]:
            mst_nnt = clean_mst(_g(row, "mst_nnt"))
            mst_npt = clean_mst(_g(row, "mst_npt"))
            ten_npt = _clean_text(_g(row, "ten_npt"))
            if not mst_nnt and not mst_npt and not ten_npt:
                continue
            nt = _clean_text(_g(row, "ngay_tao"))
            ntd = _clean_text(_g(row, "ngay_td"))
            tu_thang, den_thang = _normalize_ym_range(
                parse_ym(_g(row, "tu_thang")),
                parse_ym(_g(row, "den_thang")),
            )
            out.append(
                TmsNptRow(
                    ngay_tao=nt,
                    ngay_td=ntd,
                    mst_nnt=mst_nnt,
                    ten_nnt=_clean_text(_g(row, "ten_nnt")),
                    mst_npt=mst_npt,
                    ten_npt=ten_npt,
                    trang_thai=_clean_text(_g(row, "trang_thai")),
                    ma_tt=_clean_text(_g(row, "ma_tt")),
                    ngay_sinh=_clean_text(_g(row, "ngay_sinh")),
                    cmnd=_clean_id(_g(row, "cmnd")),
                    ho_chieu=_clean_id(_g(row, "ho_chieu")),
                    quan_he=_clean_text(_g(row, "quan_he")),
                    tu_thang=tu_thang,
                    den_thang=den_thang,
                    mau_tk=_clean_text(_g(row, "mau_tk")),
                    gks_so=_clean_text(_g(row, "gks_so")),
                    sort_date=max(_parse_dmy(nt), _parse_dmy(ntd)),
                )
            )

    if not found_any_header:
        raise ValueError("Không tìm thấy tiêu đề 'MST NNT' & 'MST NPT' trong file NPT hệ thống.")
    return out


def _resolve_latest(recs: List[TmsNptRow]) -> TmsNptRow:
    pool = [r for r in recs if r.tu_thang is not None] or recs
    pool_s = sorted(
        pool,
        key=lambda r: (r.sort_date, 1 if r.den_thang is not None else 0, ym_idx(r.tu_thang) if r.tu_thang else -1),
    )
    return pool_s[-1]


def _resolve_tms_intervals(
    recs: List[TmsNptRow],
) -> Tuple[TmsNptRow, List[Tuple[Tuple[int, int], Optional[Tuple[int, int]]]]]:
    """
    Hợp nhất lịch sử đăng ký nhiều dòng của cùng 1 cặp (NNT, NPT) trên TMS thành 1 khoảng xuyên suốt:
    1. Nếu dòng nào bị ngược Từ tháng > Đến tháng (VD: 01/2025 -> 01/2022) thì tự động đảo lại thành 01/2022 -> 01/2025.
    2. Cùng 1 mốc Từ tháng (VD: báo tăng 01/2020 -> trống, sau đó báo giảm 01/2020 -> 06/2022): giữ bản cập nhật mới nhất.
    3. Quy tắc gộp xuyên suốt nhiều lần ĐK:
       - Mốc đầu (Từ tháng) = Từ tháng sớm nhất trong lịch sử ĐK.
       - Mốc cuối (Đến tháng) = Đến tháng của lần ĐK sau cùng theo thứ tự thời gian:
         * VD 1: ĐK 01/2023–01/2024 và ĐK 01/2025–(trống) -> tính 01/2023 đến chưa có thời hạn kết thúc (None).
         * VD 2: ĐK 01/2022–(trống) và ĐK 01/2023–12/2023 -> tính 01/2022 đến 12/2023 (đã có kỳ kết thúc).
    """
    latest_meta = _resolve_latest(recs)

    by_start: Dict[Tuple[int, int], Tuple[datetime.date, Optional[Tuple[int, int]]]] = {}
    for r in recs:
        f, t = _normalize_ym_range(r.tu_thang, r.den_thang)
        if f is None:
            continue
        cand_key = (r.sort_date, 1 if t is not None else 0, ym_idx(t) if t is not None else -1)
        prev = by_start.get(f)
        if prev is None:
            by_start[f] = (r.sort_date, t)
        else:
            prev_sd, prev_t = prev
            prev_key = (prev_sd, 1 if prev_t is not None else 0, ym_idx(prev_t) if prev_t is not None else -1)
            if cand_key >= prev_key:
                by_start[f] = (r.sort_date, t)

    if not by_start:
        return latest_meta, []

    ordered: List[Tuple[Tuple[int, int], Optional[Tuple[int, int]]]] = [
        (f, by_start[f][1]) for f in sorted(by_start.keys(), key=ym_idx)
    ]

    start_ym = ordered[0][0]
    closed_ends = [t for _, t in ordered if t is not None]
    if not closed_ends:
        end_ym: Optional[Tuple[int, int]] = None
    else:
        max_closed = max(closed_ends, key=ym_idx)
        # Chỉ coi là còn hiệu lực mở (None) nếu có lần đăng ký mới bắt đầu SAU mốc kết thúc max_closed (VD: ĐK 01/2023..01/2024 rồi ĐK lại 01/2025..trống)
        has_reopen_after = any(t is None and ym_idx(f) > ym_idx(max_closed) for f, t in ordered)
        end_ym = None if has_reopen_after else max_closed
    return latest_meta, [(start_ym, end_ym)]


def _intervals_overlap(
    a1: Optional[Tuple[int, int]],
    a2: Optional[Tuple[int, int]],
    b1: Optional[Tuple[int, int]],
    b2: Optional[Tuple[int, int]],
) -> int:
    if a1 is None or a2 is None or b1 is None:
        return 0
    s1, e1 = ym_idx(a1), ym_idx(a2)
    b1, b2 = _normalize_ym_range(b1, b2)
    if b1 is None:
        return 0
    s2 = ym_idx(b1)
    e2 = ym_idx(b2) if b2 is not None else ym_idx((9999, 12))
    if e1 < s1 or e2 < s2:
        return 0
    return max(0, min(e1, e2) - max(s1, s2) + 1)


def _intervals_overlap_multi(
    a1: Optional[Tuple[int, int]],
    a2: Optional[Tuple[int, int]],
    intervals: Sequence[Tuple[Tuple[int, int], Optional[Tuple[int, int]]]],
) -> int:
    if a1 is None or a2 is None or not intervals:
        return 0
    total = 0
    for b1, b2 in intervals:
        total += _intervals_overlap(a1, a2, b1, b2)
    return total


def _format_tms_intervals(
    intervals: Sequence[Tuple[Tuple[int, int], Optional[Tuple[int, int]]]],
) -> Tuple[str, str]:
    if not intervals:
        return "", ""
    if len(intervals) == 1:
        f, t = intervals[0]
        return fmt_ym(f), (fmt_ym(t) if t else "Còn hiệu lực")
    f_str = "; ".join(fmt_ym(f) for f, _ in intervals)
    t_str = "; ".join(fmt_ym(t) if t else "Còn hiệu lực" for _, t in intervals)
    return f_str, t_str


def audit_dependents(
    rows_053: List[Row053],
    tms_rows: List[TmsNptRow],
    tax_year: Optional[int] = None,
) -> Tuple[List[NptAuditResultRow], Dict[str, Tuple[int, int]]]:
    """
    Đối chiếu toàn diện danh sách 05-3 với hệ thống TMS + Độ tuổi NPT + Trùng đăng ký NPT:
    - Chạy kiểm tra độ tuổi & trùng NPT ngay cả khi chưa nạp file TMS.
    - Trả về (danh sách kết quả chi tiết từng dòng, bản đồ per_nnt: mst_nnt -> (decl_m, disallowed_m)).
    """
    # Tự động chuẩn hóa MST (bù số 0 đứng đầu nếu thiếu) cho dữ liệu TMS
    for rec in tms_rows:
        rec.mst_nnt = clean_mst(rec.mst_nnt)
        rec.mst_npt = clean_mst(rec.mst_npt)

    by_mst: Dict[Tuple[str, str], List[TmsNptRow]] = {}
    by_doc: Dict[Tuple[str, str], List[TmsNptRow]] = {}
    by_npt_only: Dict[str, List[TmsNptRow]] = {}
    by_doc_only: Dict[str, List[TmsNptRow]] = {}

    for rec in tms_rows:
        if rec.mst_nnt and rec.mst_npt:
            for k_nnt in _mst_keys(rec.mst_nnt):
                for k_npt in _mst_keys(rec.mst_npt):
                    by_mst.setdefault((k_nnt, k_npt), []).append(rec)
        if rec.mst_nnt:
            for k_nnt in _mst_keys(rec.mst_nnt):
                for d in (rec.cmnd, rec.ho_chieu):
                    if d:
                        by_doc.setdefault((k_nnt, _norm_no_zero(d)), []).append(rec)
        if rec.mst_npt:
            for k_npt in _mst_keys(rec.mst_npt):
                by_npt_only.setdefault(k_npt, []).append(rec)
        for d in (rec.cmnd, rec.ho_chieu):
            if d:
                by_doc_only.setdefault(_norm_no_zero(d), []).append(rec)

    # Tự động chuẩn hóa MST (bù số 0 đứng đầu nếu thiếu) cho toàn bộ danh sách 05-3 trước khi đối chiếu
    for r in rows_053:
        r.mst_nnt = clean_mst(r.mst_nnt)
        r.mst_npt = clean_mst(r.mst_npt)

    # Chuẩn bị bản đồ phát hiện trùng trên 05-3 theo 3 khóa: MST NPT, Số giấy tờ, và (Họ tên + Ngày sinh)
    # Mỗi entry lưu (row_idx_in_list, mst_nnt, ym_from, ym_to)
    decl_entries_by_key: Dict[str, List[Tuple[int, str, Optional[Tuple[int, int]], Optional[Tuple[int, int]]]]] = {}
    row_keys: List[List[str]] = []

    # Suy luận năm tính thuế mặc định nếu người gọi không truyền tax_year
    inferred_yr: Optional[int] = tax_year
    if inferred_yr is None:
        for r_chk in rows_053:
            y_cand = parse_ym(r_chk.tu_thang) or parse_ym(r_chk.den_thang)
            if y_cand:
                inferred_yr = y_cand[0]
                break

    for idx, r in enumerate(rows_053):
        eff_y0 = inferred_yr or datetime.date.today().year
        ym_f, ym_t, _ = resolve_053_interval_in_year(r.tu_thang, r.den_thang, eff_y0)
        dob = parse_date_flexible(r.ngay_sinh)
        keys: List[str] = []
        if r.mst_npt:
            keys.append(f"MST:{r.mst_npt}")
        if r.so_gt and len(re.sub(r"\W", "", r.so_gt)) >= 8:
            keys.append(f"DOC:{_norm_no_zero(r.so_gt)}")
        if r.ho_ten_npt and dob is not None:
            keys.append(f"NAME:{_norm_name(r.ho_ten_npt)}|{dob.isoformat()}")
        row_keys.append(keys)
        for k in keys:
            decl_entries_by_key.setdefault(k, []).append((idx, r.mst_nnt, ym_f, ym_t))

    results: List[NptAuditResultRow] = []
    per_nnt: Dict[str, List[int]] = {}

    for idx, r in enumerate(rows_053):
        raw_f0 = parse_ym(r.tu_thang)
        raw_t0 = parse_ym(r.den_thang)
        eff_year = tax_year or inferred_yr or (raw_f0[0] if raw_f0 else (raw_t0[0] if raw_t0 else datetime.date.today().year))
        ym_f, ym_t, decl_m = resolve_053_interval_in_year(r.tu_thang, r.den_thang, eff_year)

        # 1. KIỂM TRA ĐỘ TUỔI NPT
        dob = parse_date_flexible(r.ngay_sinh)
        age_val, age_status, is_age_ok = evaluate_dependent_age(dob, r.quan_he, r.ho_ten_npt, eff_year, ym_f)

        # 2. KIỂM TRA TRÙNG NPT (TRÊN 05-3 & TRÊN HỆ THỐNG TMS)
        dup_reasons: List[str] = []
        other_nnts_053: Set[str] = set()
        same_nnt_overlap = 0

        for k in row_keys[idx]:
            for o_idx, o_mst_nnt, o_f, o_t in decl_entries_by_key.get(k, []):
                if o_idx == idx:
                    continue
                ov = _intervals_overlap(ym_f, ym_t, o_f, o_t)
                if ov > 0:
                    if o_mst_nnt and r.mst_nnt and not _is_same_mst(o_mst_nnt, r.mst_nnt):
                        other_nnts_053.add(clean_mst(o_mst_nnt))
                    elif _is_same_mst(o_mst_nnt, r.mst_nnt):
                        same_nnt_overlap = max(same_nnt_overlap, ov)

        if same_nnt_overlap > 0:
            dup_reasons.append(f"TRÙNG CÙNG NNT TRÊN 05-3 (giao nhau {same_nnt_overlap} tháng)")
        if other_nnts_053:
            dup_reasons.append(f"TRÙNG NHIỀU NNT TRÊN 05-3 (với MST {', '.join(sorted(other_nnts_053)[:2])})")

        # Kiểm tra trùng với NNT khác có thời gian giao nhau trên TMS
        if tms_rows and ym_f and ym_t:
            tms_other_nnts: Set[str] = set()
            candidates: List[TmsNptRow] = []
            if r.mst_npt:
                for k_npt in _mst_keys(r.mst_npt):
                    if k_npt in by_npt_only:
                        candidates.extend(by_npt_only[k_npt])
            if r.so_gt and len(re.sub(r"\W", "", r.so_gt)) >= 8 and _norm_no_zero(r.so_gt) in by_doc_only:
                candidates.extend(by_doc_only[_norm_no_zero(r.so_gt)])
            # Gom theo từng MST NNT khác và lấy bản hiệu lực mới nhất của NNT đó
            other_grouped: Dict[str, List[TmsNptRow]] = {}
            for cand in candidates:
                cand_nnt = clean_mst(cand.mst_nnt)
                if cand_nnt and not _is_same_mst(cand_nnt, r.mst_nnt):
                    other_grouped.setdefault(cand_nnt, []).append(cand)
            for o_mst, o_recs in other_grouped.items():
                _, o_intervals = _resolve_tms_intervals(o_recs)
                if _intervals_overlap_multi(ym_f, ym_t, o_intervals) > 0:
                    tms_other_nnts.add(o_mst)
            if tms_other_nnts:
                dup_reasons.append(f"TRÙNG NNT KHÁC TRÊN TMS (MST {', '.join(sorted(tms_other_nnts)[:2])})")

        is_dup = len(dup_reasons) > 0
        dup_status = "; ".join(dup_reasons) if is_dup else "Không trùng"

        # 3. ĐỐI CHIẾU THỜI GIAN & TRẠNG THÁI VỚI TMS (HỢP NHẤT TOÀN BỘ LỊCH SỬ NHIỀU DÒNG)
        # QUY TẮC BẮT BUỘC (Điểm c.2.1, g K1 Đ9 TT 111/2013):
        # Người phụ thuộc KHÔNG CÓ MÃ SỐ THUẾ (r.mst_npt trống) -> Không đối chiếu được đăng ký trên hệ thống thuế
        # -> BẮT BUỘC loại trừ toàn bộ số tháng giảm trừ (valid_m = 0), TUYỆT ĐỐI không kết luận KHỚP / Hợp lệ!
        matched: Optional[TmsNptRow] = None
        matched_intervals: List[Tuple[Tuple[int, int], Optional[Tuple[int, int]]]] = []
        matched_recs_map: Dict[int, TmsNptRow] = {}
        reasons: List[str] = []
        tms_f_s = ""
        tms_t_s = ""
        tms_st_s = ""

        if not r.mst_npt:
            valid_m = 0
            tms_st_s = "Không có MST NPT"
            reasons.append("LOẠI TRỪ: NPT KHÔNG CÓ MÃ SỐ THUẾ (KHÔNG ĐỐI CHIẾU ĐƯỢC ĐK HỆ THỐNG)")
        else:
            if r.mst_nnt and r.mst_npt:
                for k_nnt in _mst_keys(r.mst_nnt):
                    for k_npt in _mst_keys(r.mst_npt):
                        if (k_nnt, k_npt) in by_mst:
                            for rec in by_mst[(k_nnt, k_npt)]:
                                matched_recs_map[id(rec)] = rec
            # Chỉ fallback khớp CMND/CCCD khi giấy tờ đủ độ dài định danh (>= 8 ký tự, tránh khớp nhầm số GKS ngắn '01', '1')
            if not matched_recs_map and r.mst_nnt and r.so_gt and len(re.sub(r"\W", "", r.so_gt)) >= 8:
                norm_doc = _norm_no_zero(r.so_gt)
                for k_nnt in _mst_keys(r.mst_nnt):
                    if (k_nnt, norm_doc) in by_doc:
                        for rec in by_doc[(k_nnt, norm_doc)]:
                            if not rec.mst_npt or _is_same_mst(rec.mst_npt, r.mst_npt):
                                matched_recs_map[id(rec)] = rec
            if matched_recs_map:
                matched, matched_intervals = _resolve_tms_intervals(list(matched_recs_map.values()))

            valid_m = decl_m
            if tms_rows:
                if matched is None:
                    cands: List[TmsNptRow] = []
                    for k_npt in _mst_keys(r.mst_npt):
                        if k_npt in by_npt_only:
                            cands.extend(by_npt_only[k_npt])
                    if cands:
                        same_nnt_recs = [x for x in cands if _is_same_mst(x.mst_nnt, r.mst_nnt)]
                        if same_nnt_recs:
                            matched, matched_intervals = _resolve_tms_intervals(same_nnt_recs)
                        else:
                            others = sorted({clean_mst(x.mst_nnt) for x in cands if not _is_same_mst(x.mst_nnt, r.mst_nnt)})
                            reasons.append(f"ĐĂNG KÝ CHO NNT KHÁC ({', '.join(others[:2])})")
                            valid_m = 0
                    else:
                        reasons.append("CHƯA ĐĂNG KÝ TRÊN HỆ THỐNG")
                        valid_m = 0

                if matched is not None:
                    tms_f_s, tms_t_s = _format_tms_intervals(matched_intervals)
                    tms_st_s = f"{matched.ma_tt} - {matched.trang_thai}".strip(" -")
                    if matched.ma_tt and matched.ma_tt != "00":
                        reasons.append(f"MST NPT NGỪNG HĐ (Mã {matched.ma_tt})")
                    if not matched_intervals:
                        reasons.append("CẦN KIỂM TRA (TMS THIẾU TỪ THÁNG)")
                        valid_m = 0
                    elif ym_f and ym_t:
                        valid_m = _intervals_overlap_multi(ym_f, ym_t, matched_intervals)
                        if valid_m < decl_m:
                            reasons.append(
                                "NGOÀI THỜI GIAN ĐĂNG KÝ TMS" if valid_m == 0
                                else f"VƯỢT THỜI GIAN ĐĂNG KÝ ({decl_m - valid_m} tháng)"
                            )
            else:
                tms_st_s = "Chưa nạp file TMS"
                reasons.append("CHƯA NẠP DỮ LIỆU TMS ĐỂ ĐỐI CHIẾU")

        if not is_age_ok:
            reasons.append(age_status)
        if is_dup:
            reasons.extend(dup_reasons)

        is_ok = len(reasons) == 0
        status = "KHỚP" if is_ok else "; ".join(reasons)
        disallowed_m = max(0, decl_m - valid_m)

        results.append(
            NptAuditResultRow(
                src=r,
                decl_months=decl_m,
                age=age_val,
                age_status=age_status,
                is_age_ok=is_age_ok,
                dup_status=dup_status,
                is_dup=is_dup,
                tms_from=tms_f_s,
                tms_to=tms_t_s,
                tms_status=tms_st_s,
                valid_months=valid_m,
                disallowed_months=disallowed_m,
                status=status,
                is_ok=is_ok,
            )
        )
        nnt_key = clean_mst(r.mst_nnt)
        if nnt_key:
            acc = per_nnt.setdefault(nnt_key, [0, 0])
            acc[0] += decl_m
            acc[1] += disallowed_m

    return results, {k: (v[0], v[1]) for k, v in per_nnt.items()}
