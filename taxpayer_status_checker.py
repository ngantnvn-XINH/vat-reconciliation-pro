# -*- coding: utf-8 -*-
"""
taxpayer_status_checker.py
--------------------------
Module đọc Danh bạ Trạng thái hoạt động Người nộp thuế (Excel / CSV do người dùng cung cấp
hoặc xuất từ Tổng cục Thuế / Tab 2) và đối chiếu rà soát rủi ro từng hóa đơn Đầu vào / Đầu ra:
- Phát hiện hóa đơn từ DN Bỏ địa chỉ ĐKKD / Ngừng hoạt động / Đã đóng MST (RỦI RO CAO).
- Phát hiện hóa đơn từ DN Tạm ngừng kinh doanh / Chờ đóng MST (CẢNH BÁO).
- Nếu Danh bạ có cột Ngày ngừng / Ngày khóa MST: đối chiếu Ngày HĐ vs Ngày ngừng để cảnh báo
  "HĐ phát sinh SAU ngày ngừng/khóa MST".
- Tổng hợp rủi ro theo từng MST và chi tiết từng hóa đơn.
"""

import datetime
import os
import re
from collections import defaultdict
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

from excel_normalizer import (
    SUPPORTED_TABULAR_EXTS,
    clean_str,
    normalize_mst,
    parse_date,
    resolve_input_paths,
)
from mst_lookup import normalize_mst_code
from tabular_reader import read_tabular_sheets


def _norm_header_text(val: Any) -> str:
    s = clean_str(val).lower()
    s = re.sub(r"[\r\n\t]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _canonical_mst(val: Any) -> str:
    m = normalize_mst_code(val)
    if m:
        return m
    return normalize_mst(val)


def _detect_directory_headers(rows: List[List[Any]]) -> Tuple[int, Dict[str, int]]:
    """
    Tự động dò dòng tiêu đề trong file Danh bạ Trạng thái NNT.
    Trả về (header_row_index, col_map).
    """
    best_row = -1
    best_map: Dict[str, int] = {}
    best_score = 0

    max_scan = min(len(rows), 25)
    for r_idx in range(max_scan):
        row = rows[r_idx]
        if not row:
            continue
        col_map: Dict[str, int] = {}
        for c_idx, cell in enumerate(row):
            h = _norm_header_text(cell)
            if not h:
                continue

            if "mst" not in col_map and (
                h in ("mst", "ma so thue", "mã số thuế", "tax code", "tax_code")
                or "mã số thuế" in h
                or "ma so thue" in h
                or re.search(r"\bmst\b", h)
            ):
                col_map["mst"] = c_idx
                continue

            if any(
                k in h for k in ("tên người nộp thuế", "ten nguoi nop thue", "tên doanh nghiệp", "tên nnt", "ten nnt", "tên đơn vị", "tên công ty")
            ):
                # Ưu tiên cột "Tên người nộp thuế" / "Tên doanh nghiệp", tuyệt đối không lấy cột "Người nộp thuế"
                if "ten_nnt" not in col_map or "tên người nộp thuế" in h or "ten nguoi nop thue" in h:
                    col_map["ten_nnt"] = c_idx
                continue

            if "tinh_trang" not in col_map and any(
                k in h for k in ("tình trạng", "trạng thái", "tinh trang", "trang thai", "hoạt động")
            ):
                col_map["tinh_trang"] = c_idx
                continue

            if "rui_ro" not in col_map and any(
                k in h for k in ("rủi ro", "rui ro", "cảnh báo", "phân loại")
            ):
                col_map["rui_ro"] = c_idx
                continue

            if "ngay_thay_doi" not in col_map and any(
                k in h for k in ("ngày ngừng", "ngày đóng", "ngày khóa", "ngày chấm dứt", "ngày thay đổi", "ngày bỏ địa chỉ", "hiệu lực")
            ):
                col_map["ngay_thay_doi"] = c_idx
                continue

            if "dia_chi" not in col_map and any(k in h for k in ("địa chỉ", "dia chi", "trụ sở")):
                col_map["dia_chi"] = c_idx
                continue

            if "ghi_chu" not in col_map and any(k in h for k in ("ghi chú", "ghi chu", "diễn giải", "note")):
                col_map["ghi_chu"] = c_idx
                continue

        score = len(col_map) + (3 if "mst" in col_map else 0) + (2 if "tinh_trang" in col_map else 0)
        if "mst" in col_map and score > best_score:
            best_score = score
            best_row = r_idx
            best_map = col_map

    return best_row, best_map


def classify_taxpayer_status(status_text: str, risk_text: str = "") -> str:
    """
    Chuẩn hóa mức độ rủi ro từ chuỗi tình trạng hoạt động & đánh giá rủi ro trong file danh bạ.
    """
    combined = f"{status_text} {risk_text}".strip()
    if not combined:
        return "Chưa rõ trạng thái"
    low = combined.lower()
    if any(
        k in low
        for k in (
            "rủi ro cao",
            "không hoạt động tại địa chỉ",
            "bỏ địa chỉ",
            "ngừng hoạt động",
            "đã chấm dứt hiệu lực",
            "chấm dứt hiệu lực",
            "đóng mst",
            "khóa mst",
            "cưỡng chế",
            "bỏ trốn",
            "mất tích",
        )
    ):
        return "RỦI RO CAO - Ngừng/Khóa/Bỏ địa chỉ"
    if any(
        k in low
        for k in (
            "cảnh báo",
            "tạm ngừng",
            "tạm nghỉ",
            "chờ đóng",
            "làm thủ tục chấm dứt",
        )
    ):
        return "CẢNH BÁO - Tạm ngừng/Chờ đóng MST"
    if any(k in low for k in ("an toàn", "đang hoạt động")):
        return "An toàn - Đang hoạt động"
    return f"CẦN RÀ SOÁT ({status_text or risk_text})"


def load_taxpayer_directory(
    path_or_paths: Union[str, List[str]],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, Dict[str, Any]]:
    """
    Nạp Danh bạ Trạng thái hoạt động NNT từ 1 file, nhiều file hoặc cả thư mục Excel/CSV.
    Trả về dict map: canonical_mst -> info dict.
    """
    files = resolve_input_paths(path_or_paths, SUPPORTED_TABULAR_EXTS)
    directory: Dict[str, Dict[str, Any]] = {}

    for fp in files:
        fname = os.path.basename(fp)
        sheets = read_tabular_sheets(fp)
        loaded_in_file = 0
        for sname, rows in sheets.items():
            hdr_row, col_map = _detect_directory_headers(rows)
            if hdr_row < 0 or "mst" not in col_map:
                continue

            for r in rows[hdr_row + 1 :]:
                if not r or col_map["mst"] >= len(r):
                    continue
                mst_raw = r[col_map["mst"]]
                mst_key = _canonical_mst(mst_raw)
                if not mst_key:
                    continue

                ten_nnt = clean_str(r[col_map["ten_nnt"]]) if "ten_nnt" in col_map and col_map["ten_nnt"] < len(r) else ""
                tinh_trang = clean_str(r[col_map["tinh_trang"]]) if "tinh_trang" in col_map and col_map["tinh_trang"] < len(r) else ""
                rui_ro_raw = clean_str(r[col_map["rui_ro"]]) if "rui_ro" in col_map and col_map["rui_ro"] < len(r) else ""
                dia_chi = clean_str(r[col_map["dia_chi"]]) if "dia_chi" in col_map and col_map["dia_chi"] < len(r) else ""
                ghi_chu = clean_str(r[col_map["ghi_chu"]]) if "ghi_chu" in col_map and col_map["ghi_chu"] < len(r) else ""

                ngay_dt: Optional[datetime.date] = None
                ngay_str = ""
                if "ngay_thay_doi" in col_map and col_map["ngay_thay_doi"] < len(r):
                    ngay_dt, ngay_str = parse_date(r[col_map["ngay_thay_doi"]])

                risk_level = classify_taxpayer_status(tinh_trang, rui_ro_raw)
                info = {
                    "mst": mst_key,
                    "ten_nnt": ten_nnt,
                    "tinh_trang": tinh_trang or rui_ro_raw or "Chưa rõ",
                    "rui_ro": risk_level,
                    "ngay_thay_doi": ngay_str,
                    "ngay_thay_doi_date": ngay_dt,
                    "dia_chi": dia_chi,
                    "ghi_chu": ghi_chu,
                    "source": f"{fname} [{sname}]",
                }
                # Ưu tiên giữ bản ghi có thông tin đầy đủ / rủi ro cao nếu trùng MST giữa các sheet
                if mst_key not in directory or (
                    "RỦI RO CAO" in risk_level and "RỦI RO CAO" not in directory[mst_key].get("rui_ro", "")
                ):
                    directory[mst_key] = info
                loaded_in_file += 1

        if log_fn:
            log_fn(f"   + Danh bạ NNT [{fname}]: nạp {loaded_in_file:,} dòng thông tin MST.")

    return directory


def screen_invoices_against_directory(
    invoices_by_side: List[Tuple[str, List[Dict[str, Any]]]],
    directory_map: Dict[str, Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Đối chiếu danh sách hóa đơn (Đầu vào / Đầu ra) với Danh bạ Trạng thái NNT.
    invoices_by_side: list of (side_label, records), ví dụ [("Đầu vào", in_list), ("Đầu ra", out_list)].
    """
    screened_rows: List[Dict[str, Any]] = []
    flagged_rows: List[Dict[str, Any]] = []
    mst_summary_acc: Dict[str, Dict[str, Any]] = {}

    totals = {
        "total_invoices": 0,
        "high_risk_count": 0,
        "warn_count": 0,
        "missing_count": 0,
        "safe_count": 0,
        "high_risk_amount": 0.0,
        "high_risk_tax": 0.0,
    }

    for side_label, inv_list in invoices_by_side:
        for rec in inv_list:
            totals["total_invoices"] += 1
            mst_key = _canonical_mst(rec.get("mst", ""))
            ds = float(rec.get("doanh_so") or 0.0)
            tt = float(rec.get("tien_thue") or 0.0)
            inv_date: Optional[datetime.date] = rec.get("ngay_hd_date")
            if inv_date is None and rec.get("ngay_hd"):
                inv_date, _ = parse_date(rec.get("ngay_hd"))

            dir_info = directory_map.get(mst_key) if mst_key else None
            if not mst_key:
                status_nnt = "Thiếu MST trên hóa đơn"
                risk_inv = "CẢNH BÁO - Thiếu MST"
                ten_nnt_dir = ""
                ngay_td_str = ""
                totals["missing_count"] += 1
            elif dir_info is None:
                status_nnt = "Không có trong Danh bạ NNT cung cấp"
                risk_inv = "CẦN KIỂM TRA - Ngoài danh bạ NNT"
                ten_nnt_dir = ""
                ngay_td_str = ""
                totals["missing_count"] += 1
            else:
                status_nnt = dir_info.get("tinh_trang", "")
                base_risk = dir_info.get("rui_ro", "")
                ten_nnt_dir = dir_info.get("ten_nnt", "")
                ngay_td_str = dir_info.get("ngay_thay_doi", "")
                ngay_td_dt: Optional[datetime.date] = dir_info.get("ngay_thay_doi_date")

                if "RỦI RO CAO" in base_risk:
                    if ngay_td_dt and inv_date and inv_date >= ngay_td_dt:
                        risk_inv = f"RỦI RO ĐẶC BIỆT CAO - HĐ phát sinh sau/tại ngày ngừng ({ngay_td_str})"
                    elif ngay_td_dt and inv_date and inv_date < ngay_td_dt:
                        risk_inv = f"RỦI RO CAO (HĐ trước ngày ngừng {ngay_td_str} - Cần rà soát)"
                    else:
                        risk_inv = base_risk
                    totals["high_risk_count"] += 1
                    totals["high_risk_amount"] += ds
                    totals["high_risk_tax"] += tt
                elif "CẢNH BÁO" in base_risk:
                    if ngay_td_dt and inv_date and inv_date >= ngay_td_dt:
                        risk_inv = f"CẢNH BÁO CAO - HĐ phát sinh trong/sau ngày tạm ngừng ({ngay_td_str})"
                    else:
                        risk_inv = base_risk
                    totals["warn_count"] += 1
                elif "An toàn" in base_risk:
                    risk_inv = "An toàn"
                    totals["safe_count"] += 1
                else:
                    risk_inv = base_risk or "Chưa rõ trạng thái"
                    totals["warn_count"] += 1

            row_out = {
                "loai_hd": side_label,
                "so_hd": rec.get("so_hd", ""),
                "ky_hieu": rec.get("ky_hieu", ""),
                "ngay_hd": rec.get("ngay_hd", ""),
                "mst": mst_key or str(rec.get("mst", "")),
                "ten_doi_tac_hd": rec.get("ten_doi_tac", ""),
                "ten_nnt_danh_ba": ten_nnt_dir,
                "tinh_trang_nnt": status_nnt,
                "ngay_thay_doi_nnt": ngay_td_str,
                "doanh_so": ds,
                "tien_thue": tt,
                "ket_qua_rui_ro": risk_inv,
                "source_file": rec.get("source_file", ""),
            }
            screened_rows.append(row_out)

            if not risk_inv.startswith("An toàn"):
                flagged_rows.append(row_out)
                sum_key = f"{side_label}||{row_out['mst']}"
                if sum_key not in mst_summary_acc:
                    mst_summary_acc[sum_key] = {
                        "loai_hd": side_label,
                        "mst": row_out["mst"],
                        "ten_nnt": ten_nnt_dir or row_out["ten_doi_tac_hd"],
                        "tinh_trang_nnt": status_nnt,
                        "ngay_thay_doi_nnt": ngay_td_str,
                        "ket_qua_rui_ro": risk_inv,
                        "so_luong_hd": 0,
                        "tong_doanh_so": 0.0,
                        "tong_tien_thue": 0.0,
                    }
                acc = mst_summary_acc[sum_key]
                acc["so_luong_hd"] += 1
                acc["tong_doanh_so"] += ds
                acc["tong_tien_thue"] += tt
                if "RỦI RO ĐẶC BIỆT CAO" in risk_inv:
                    acc["ket_qua_rui_ro"] = risk_inv

    mst_summary = sorted(
        mst_summary_acc.values(),
        key=lambda x: (0 if "RỦI RO" in x["ket_qua_rui_ro"] else 1, -x["tong_tien_thue"]),
    )

    return {
        "directory_count": len(directory_map),
        "screened_rows": screened_rows,
        "flagged_rows": flagged_rows,
        "mst_summary": mst_summary,
        "totals": totals,
    }
