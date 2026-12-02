# -*- coding: utf-8 -*-
"""
reconciler.py
-------------
Trái tim xử lý đối chiếu số liệu thuế GTGT:
1. Đối chiếu HĐĐT Bán ra (GDT) vs Bảng kê Bán ra (Kế toán nội bộ)
2. Đối chiếu HĐĐT Mua vào (GDT) vs Bảng kê Mua vào (Kế toán nội bộ)
3. Đối chiếu Tổng hợp Mua vào / Bán ra vs Tờ khai thuế GTGT (Chỉ tiêu [23], [24], [25], [26], [29], [30], [32], [32a], [34], [35])

Cơ chế so khớp thông minh 4 tầng (Multi-tier Matching):
- Tầng 1: Khớp chính xác Ký hiệu chuẩn hóa + Số HĐ + MST.
- Tầng 2: Khớp Ký hiệu bỏ chữ số mẫu số đầu (VD: '1C23TYY' vs 'C23TYY') + Số HĐ + (MST hoặc Ngày HĐ).
- Tầng 3: Khớp Số HĐ + Ngày HĐ + (MST hoặc Tên đối tác hoặc Doanh số).
- Tầng 4: Khớp Số HĐ + MST (khi 1 bên bỏ trống Ký hiệu).
"""

import collections
import datetime
import re
from typing import List, Dict, Any, Tuple, Optional


THRESHOLD_DATE_5M = datetime.date(2025, 7, 1)


def _parse_iso_or_vn_date(val: Any) -> Optional[datetime.date]:
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val or '').strip()
    if not s:
        return None
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y'):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def get_non_cash_threshold(ngay_hd: Any) -> float:
    """Ngưỡng bắt buộc thanh toán qua ngân hàng: >= 20tr trước 01/07/2025; >= 5tr từ 01/07/2025."""
    dt = _parse_iso_or_vn_date(ngay_hd)
    if dt is not None and dt >= THRESHOLD_DATE_5M:
        return 5_000_000.0
    return 20_000_000.0


def clean_so_hd_key(so_hd: Any) -> str:
    return str(so_hd or '').strip().lstrip('0') or '0'


def clean_kh_key(ky_hieu: Any) -> str:
    kh = re.sub(r'[\s/\-_]', '', str(ky_hieu or '').strip().upper())
    return kh


def strip_model_prefix(kh: str) -> str:
    """Chuyển '1C23TAA' -> 'C23TAA' để so khớp khi 1 bên tách riêng cột mẫu số '1'."""
    if len(kh) == 7 and kh[0] in ('1', '2') and kh[1] in ('C', 'K'):
        return kh[1:]
    return kh


def clean_mst_key(mst: Any) -> str:
    return re.sub(r'[\s\-]', '', str(mst or '').strip())


class VatReconciler:
    @staticmethod
    def match_invoices(
        gdt_list: List[Dict[str, Any]], 
        internal_list: List[Dict[str, Any]],
        match_type: str = "Đầu vào"
    ) -> Dict[str, Any]:
        # Lập chỉ mục theo Số HĐ đã bỏ số 0 đầu để tìm ứng viên cực nhanh O(1)
        by_so_hd: Dict[str, List[Dict[str, Any]]] = {}
        for item in internal_list:
            so_k = clean_so_hd_key(item.get('so_hd', ''))
            by_so_hd.setdefault(so_k, []).append(item)
            
        matched_perfect = []
        matched_diff_amount = []
        only_in_gdt = []
        used_internal_ids = set()
        
        for g_item in gdt_list:
            g_so = clean_so_hd_key(g_item.get('so_hd', ''))
            g_kh = clean_kh_key(g_item.get('ky_hieu', ''))
            g_kh_short = strip_model_prefix(g_kh)
            g_mst = clean_mst_key(g_item.get('mst', ''))
            g_date = str(g_item.get('ngay_hd', '')).strip()
            g_ds = float(g_item.get('doanh_so', 0) or 0)

            candidates = [c for c in by_so_hd.get(g_so, []) if id(c) not in used_internal_ids]
            chosen = None

            if candidates:
                # Chấm điểm từng ứng viên có cùng Số HĐ
                best_cand = None
                best_score = -1
                for c in candidates:
                    c_kh = clean_kh_key(c.get('ky_hieu', ''))
                    c_kh_short = strip_model_prefix(c_kh)
                    c_mst = clean_mst_key(c.get('mst', ''))
                    c_date = str(c.get('ngay_hd', '')).strip()
                    c_ds = float(c.get('doanh_so', 0) or 0)

                    score = 0
                    # Kiểm tra xung đột cứng: nếu cả 2 bên đều có MST khác rỗng mà khác hẳn nhau (và ngày cũng khác) -> không ghép nhầm
                    if g_mst and c_mst and g_mst != c_mst and g_date and c_date and g_date != c_date:
                        continue

                    if g_kh and c_kh:
                        if g_kh == c_kh or g_kh_short == c_kh_short:
                            score += 50
                        elif g_kh[-3:] == c_kh[-3:]:
                            # Cùng 3 chữ cuối ký hiệu (VD: Sheet1 ghi nhầm năm 1C22TYY vs 1C23TYY như trong Book1)
                            score += 25
                        else:
                            # Khác ký hiệu hoàn toàn
                            continue

                    if g_date and c_date and g_date == c_date:
                        score += 40
                    if g_mst and c_mst and g_mst == c_mst:
                        score += 40
                    if abs(g_ds - c_ds) <= 5.0:
                        score += 30

                    # Chỉ chấp nhận ghép nếu đạt tối thiểu 1 tiêu chí neo (cùng ký hiệu, hoặc cùng ngày, hoặc cùng MST, hoặc cùng số tiền)
                    if score >= 30 and score > best_score:
                        best_score = score
                        best_cand = c

                chosen = best_cand

            if chosen is not None:
                used_internal_ids.add(id(chosen))
                diff_ds = round(float(g_item.get('doanh_so', 0)) - float(chosen.get('doanh_so', 0)), 2)
                diff_thue = round(float(g_item.get('tien_thue', 0)) - float(chosen.get('tien_thue', 0)), 2)
                
                record = {
                    'ky_hieu_gdt': g_item.get('ky_hieu', ''),
                    'so_hd_gdt': g_item.get('so_hd', ''),
                    'ngay_hd_gdt': g_item.get('ngay_hd', ''),
                    'mst_gdt': g_item.get('mst', ''),
                    'ten_dt_gdt': g_item.get('ten_doi_tac', ''),
                    'doanh_so_gdt': g_item.get('doanh_so', 0),
                    'tien_thue_gdt': g_item.get('tien_thue', 0),
                    
                    'ky_hieu_nb': chosen.get('ky_hieu', ''),
                    'so_hd_nb': chosen.get('so_hd', ''),
                    'ngay_hd_nb': chosen.get('ngay_hd', ''),
                    'mst_nb': chosen.get('mst', ''),
                    'ten_dt_nb': chosen.get('ten_doi_tac', ''),
                    'doanh_so_nb': chosen.get('doanh_so', 0),
                    'tien_thue_nb': chosen.get('tien_thue', 0),
                    
                    'diff_doanh_so': diff_ds,
                    'diff_tien_thue': diff_thue,
                    'dien_giai': chosen.get('dien_giai') or g_item.get('dien_giai', '')
                }
                
                # Dung sai làm tròn 5 VND (do quy đổi ngoại tệ USD * tỷ giá hoặc làm tròn số lẻ)
                if abs(diff_ds) <= 5.0 and abs(diff_thue) <= 5.0:
                    record['trang_thai'] = 'Khớp hoàn toàn'
                    matched_perfect.append(record)
                else:
                    record['trang_thai'] = 'Khớp HĐ nhưng lệch tiền'
                    matched_diff_amount.append(record)
            else:
                only_in_gdt.append(g_item)
                
        only_in_internal = [it for it in internal_list if id(it) not in used_internal_ids]
                
        tot_gdt_ds = sum(x.get('doanh_so', 0) for x in gdt_list)
        tot_gdt_thue = sum(x.get('tien_thue', 0) for x in gdt_list)
        tot_nb_ds = sum(x.get('doanh_so', 0) for x in internal_list)
        tot_nb_thue = sum(x.get('tien_thue', 0) for x in internal_list)
        
        target_for_risk = internal_list if internal_list else gdt_list
        source_lbl = "Nội bộ" if internal_list else "TCT"
        risk_analysis = VatReconciler.analyze_invoice_risks(target_for_risk, source_label=source_lbl)

        return {
            'match_type': match_type,
            'summary': {
                'total_gdt_count': len(gdt_list),
                'total_gdt_doanh_so': tot_gdt_ds,
                'total_gdt_tien_thue': tot_gdt_thue,
                
                'total_internal_count': len(internal_list),
                'total_internal_doanh_so': tot_nb_ds,
                'total_internal_tien_thue': tot_nb_thue,
                
                'diff_doanh_so': tot_gdt_ds - tot_nb_ds,
                'diff_tien_thue': tot_gdt_thue - tot_nb_thue,
                
                'matched_count': len(matched_perfect),
                'diff_amount_count': len(matched_diff_amount),
                'only_in_gdt_count': len(only_in_gdt),
                'only_in_internal_count': len(only_in_internal),
                'duplicate_4cond_count': risk_analysis['duplicate_count'],
                'over_threshold_count': risk_analysis['over_threshold_count'],
                'split_same_day_count': risk_analysis['split_same_day_count'],
            },
            'matched_perfect': matched_perfect,
            'matched_diff_amount': matched_diff_amount,
            'only_in_gdt': only_in_gdt,
            'only_in_internal': only_in_internal,
            'risk_analysis': risk_analysis,
        }

    @staticmethod
    def analyze_invoice_risks(
        invoices: List[Dict[str, Any]],
        source_label: str = "Nội bộ",
    ) -> Dict[str, Any]:
        """
        Phân tích rủi ro hóa đơn theo 2 công thức trọng tâm:
        1. Trùng hóa đơn 4 điều kiện: (Số HĐ, Ngày HĐ, MST, Tiền hàng).
        2. Tổng cùng ngày theo nhà cung cấp (Ngày HĐ, MST) vượt ngưỡng bắt buộc TTNH
           (>= 20 triệu trước 01/07/2025; >= 5 triệu từ 01/07/2025), phát hiện hóa đơn chia nhỏ.
        """
        dup_counter: Dict[Tuple[str, str, str, int], int] = collections.Counter()
        same_day_totals: Dict[Tuple[str, str], float] = collections.defaultdict(float)

        for item in invoices:
            so_clean = str(item.get('so_hd', '') or '').strip().lstrip('0') or '0'
            ngay_s = str(item.get('ngay_hd', '') or '').strip()
            mst_clean = str(item.get('mst', '') or '').strip().replace('-', '').replace(' ', '')
            ds_val = float(item.get('doanh_so', 0) or 0)
            thue_val = float(item.get('tien_thue', 0) or 0)
            tong_val = float(item.get('tong_tien', ds_val + thue_val) or (ds_val + thue_val))

            dup_counter[(so_clean, ngay_s, mst_clean, int(round(ds_val)))] += 1
            if ngay_s and mst_clean:
                same_day_totals[(ngay_s, mst_clean)] += tong_val

        flagged_rows: List[Dict[str, Any]] = []
        dup_count = 0
        over_thresh_count = 0
        split_same_day_count = 0

        for item in invoices:
            so_clean = str(item.get('so_hd', '') or '').strip().lstrip('0') or '0'
            ngay_s = str(item.get('ngay_hd', '') or '').strip()
            mst_clean = str(item.get('mst', '') or '').strip().replace('-', '').replace(' ', '')
            ds_val = float(item.get('doanh_so', 0) or 0)
            thue_val = float(item.get('tien_thue', 0) or 0)
            tong_val = float(item.get('tong_tien', ds_val + thue_val) or (ds_val + thue_val))

            dup_n = dup_counter.get((so_clean, ngay_s, mst_clean, int(round(ds_val))), 1)
            day_sum = same_day_totals.get((ngay_s, mst_clean), tong_val) if (ngay_s and mst_clean) else tong_val
            thresh = get_non_cash_threshold(item.get('ngay_hd_date') or ngay_s)

            is_dup = dup_n > 1
            is_over = day_sum >= thresh
            is_split = is_over and tong_val < thresh

            if not is_dup and not is_over:
                continue

            if is_dup:
                dup_count += 1
            if is_over:
                over_thresh_count += 1
            if is_split:
                split_same_day_count += 1

            reasons = []
            if is_dup:
                reasons.append(f"Trùng HĐ 4ĐK ({dup_n} lần)")
            if is_split:
                reasons.append(f"Chia nhỏ cùng ngày >= {int(thresh // 1_000_000)}tr (Bắt buộc CK NH)")
            elif is_over:
                reasons.append(f"HĐ >= {int(thresh // 1_000_000)}tr (Bắt buộc CK NH)")

            flagged_rows.append({
                'nguon': source_label,
                'so_hd': item.get('so_hd', ''),
                'ky_hieu': item.get('ky_hieu', ''),
                'ngay_hd': ngay_s,
                'mst': item.get('mst', ''),
                'ten_doi_tac': item.get('ten_doi_tac', ''),
                'doanh_so': ds_val,
                'tien_thue': thue_val,
                'tong_tien': tong_val,
                'so_lan_trung': dup_n,
                'tong_cung_ngay': day_sum,
                'nguong_ttnh': thresh,
                'canh_bao': "; ".join(reasons),
            })

        return {
            'duplicate_count': dup_count,
            'over_threshold_count': over_thresh_count,
            'split_same_day_count': split_same_day_count,
            'flagged_rows': flagged_rows,
        }

    @staticmethod
    def reconcile_with_vat_return(
        in_invoices: List[Dict[str, Any]], 
        out_invoices: List[Dict[str, Any]], 
        vat_return: Dict[str, Any]
    ) -> Dict[str, Any]:
        sum_in_ds = sum(x.get('doanh_so', 0) for x in in_invoices)
        sum_in_thue = sum(x.get('tien_thue', 0) for x in in_invoices)
        
        out_kct_ds = sum(x.get('doanh_so', 0) for x in out_invoices if x.get('thue_suat_float') == -1.0)
        out_0_ds = sum(x.get('doanh_so', 0) for x in out_invoices if x.get('thue_suat_float') == 0.0)
        out_5_ds = sum(x.get('doanh_so', 0) for x in out_invoices if 0.045 <= x.get('thue_suat_float', 0) <= 0.055)
        out_5_thue = sum(x.get('tien_thue', 0) for x in out_invoices if 0.045 <= x.get('thue_suat_float', 0) <= 0.055)
        
        out_10_ds = sum(x.get('doanh_so', 0) for x in out_invoices if x.get('thue_suat_float', 0) >= 0.075)
        out_10_thue = sum(x.get('tien_thue', 0) for x in out_invoices if x.get('thue_suat_float', 0) >= 0.075)
        
        out_kkt_ds = sum(x.get('doanh_so', 0) for x in out_invoices if x.get('thue_suat_float') == -2.0)
        
        tot_out_ds = sum(x.get('doanh_so', 0) for x in out_invoices)
        tot_out_thue = sum(x.get('tien_thue', 0) for x in out_invoices)
        
        comparisons = [
            {
                'chi_tieu_ma': '[23]',
                'ten_chi_tieu': 'Giá trị HHDV mua vào trong kỳ',
                'so_hoa_don': sum_in_ds,
                'so_to_khai': vat_return.get('ct23', 0),
                'chenh_lech': sum_in_ds - vat_return.get('ct23', 0),
                'loai': 'Đầu vào'
            },
            {
                'chi_tieu_ma': '[24]',
                'ten_chi_tieu': 'Thuế GTGT HHDV mua vào trong kỳ',
                'so_hoa_don': sum_in_thue,
                'so_to_khai': vat_return.get('ct24', 0),
                'chenh_lech': sum_in_thue - vat_return.get('ct24', 0),
                'loai': 'Đầu vào'
            },
            {
                'chi_tieu_ma': '[25]',
                'ten_chi_tieu': 'Thuế GTGT đầu vào được khấu trừ',
                'so_hoa_don': sum_in_thue,
                'so_to_khai': vat_return.get('ct25', 0),
                'chenh_lech': sum_in_thue - vat_return.get('ct25', 0),
                'loai': 'Đầu vào (Khấu trừ)'
            },
            {
                'chi_tieu_ma': '[26]',
                'ten_chi_tieu': 'Doanh thu HHDV bán ra không chịu thuế (KCT)',
                'so_hoa_don': out_kct_ds,
                'so_to_khai': vat_return.get('ct26', 0),
                'chenh_lech': out_kct_ds - vat_return.get('ct26', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[29]',
                'ten_chi_tieu': 'Doanh thu HHDV thuế suất 0%',
                'so_hoa_don': out_0_ds,
                'so_to_khai': vat_return.get('ct29', 0),
                'chenh_lech': out_0_ds - vat_return.get('ct29', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[30]',
                'ten_chi_tieu': 'Doanh thu HHDV thuế suất 5%',
                'so_hoa_don': out_5_ds,
                'so_to_khai': vat_return.get('ct30', 0),
                'chenh_lech': out_5_ds - vat_return.get('ct30', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[31]',
                'ten_chi_tieu': 'Thuế GTGT của HHDV thuế suất 5%',
                'so_hoa_don': out_5_thue,
                'so_to_khai': vat_return.get('ct31', 0),
                'chenh_lech': out_5_thue - vat_return.get('ct31', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[32]',
                'ten_chi_tieu': 'Doanh thu HHDV thuế suất 10% (và 8%)',
                'so_hoa_don': out_10_ds,
                'so_to_khai': vat_return.get('ct32', 0),
                'chenh_lech': out_10_ds - vat_return.get('ct32', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[33]',
                'ten_chi_tieu': 'Thuế GTGT của HHDV thuế suất 10% (và 8%)',
                'so_hoa_don': out_10_thue,
                'so_to_khai': vat_return.get('ct33', 0),
                'chenh_lech': out_10_thue - vat_return.get('ct33', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[32a]',
                'ten_chi_tieu': 'Doanh thu HHDV không phải tính nộp thuế (KKT)',
                'so_hoa_don': out_kkt_ds,
                'so_to_khai': vat_return.get('ct32a', 0),
                'chenh_lech': out_kkt_ds - vat_return.get('ct32a', 0),
                'loai': 'Đầu ra'
            },
            {
                'chi_tieu_ma': '[34]',
                'ten_chi_tieu': 'Tổng doanh thu bán ra',
                'so_hoa_don': tot_out_ds,
                'so_to_khai': vat_return.get('ct34', 0),
                'chenh_lech': tot_out_ds - vat_return.get('ct34', 0),
                'loai': 'Đầu ra (Tổng)'
            },
            {
                'chi_tieu_ma': '[35]',
                'ten_chi_tieu': 'Tổng thuế GTGT đầu ra',
                'so_hoa_don': tot_out_thue,
                'so_to_khai': vat_return.get('ct35', 0),
                'chenh_lech': tot_out_thue - vat_return.get('ct35', 0),
                'loai': 'Đầu ra (Tổng)'
            }
        ]
        
        all_matched = True
        for c in comparisons:
            diff = abs(c['chenh_lech'])
            if diff < 1.0:
                c['danh_gia'] = 'Khớp 100%'
            elif diff <= 1000:
                c['danh_gia'] = 'Lệch nhỏ (Làm tròn)'
            else:
                c['danh_gia'] = 'LỆCH - CẦN RÀ SOÁT'
                all_matched = False

        # Bổ sung đối chiếu chỉ tiêu điều chỉnh [37], [38] và kiểm tra nhân sai thuế suất bán ra
        ct37_val = float(vat_return.get('ct37', 0) or 0)
        ct38_val = float(vat_return.get('ct38', 0) or 0)
        comparisons.extend([
            {
                'chi_tieu_ma': '[37]',
                'ten_chi_tieu': 'Điều chỉnh giảm thuế GTGT còn được khấu trừ các kỳ trước',
                'so_hoa_don': 0.0,
                'so_to_khai': ct37_val,
                'chenh_lech': -ct37_val,
                'loai': 'Điều chỉnh kỳ trước',
                'danh_gia': 'Có ĐC giảm [37] - Kiểm tra KHBS' if ct37_val > 0 else 'Khớp 100%',
            },
            {
                'chi_tieu_ma': '[38]',
                'ten_chi_tieu': 'Điều chỉnh tăng thuế GTGT còn được khấu trừ các kỳ trước',
                'so_hoa_don': 0.0,
                'so_to_khai': ct38_val,
                'chenh_lech': ct38_val,
                'loai': 'Điều chỉnh kỳ trước',
                'danh_gia': 'Có ĐC tăng [38] - Kiểm tra KHBS' if ct38_val > 0 else 'Khớp 100%',
            },
        ])

        ct30_val = float(vat_return.get('ct30', 0) or 0)
        ct31_val = float(vat_return.get('ct31', 0) or 0)
        ct32_val = float(vat_return.get('ct32', 0) or 0)
        ct33_val = float(vat_return.get('ct33', 0) or 0)
        diff_5_pct = ct31_val - round(ct30_val * 0.05)
        err_5_pct = abs(diff_5_pct) > 1000
        err_10_pct = ct32_val > 0 and (
            ct33_val < round(ct32_val * 0.08) - 1000 or ct33_val > round(ct32_val * 0.10) + 1000
        )

        output_rate_errors: List[Dict[str, Any]] = []
        for inv in out_invoices:
            ts_f = float(inv.get('thue_suat_float', -1.0) or 0.0)
            if ts_f < 0:
                continue
            ds_i = float(inv.get('doanh_so', 0) or 0)
            thue_i = float(inv.get('tien_thue', 0) or 0)
            exp_i = round(ds_i * ts_f)
            if abs(thue_i - exp_i) > 1000:
                output_rate_errors.append({
                    'so_hd': inv.get('so_hd', ''),
                    'ngay_hd': inv.get('ngay_hd', ''),
                    'doanh_so': ds_i,
                    'thue_suat': inv.get('thue_suat_text', ''),
                    'tien_thue_hd': thue_i,
                    'tien_thue_dung': exp_i,
                    'chenh_lech': thue_i - exp_i,
                })

        return {
            'vat_return_info': vat_return,
            'comparisons': comparisons,
            'is_perfect_match': all_matched,
            'summary_in_doanh_so': sum_in_ds,
            'summary_in_tien_thue': sum_in_thue,
            'summary_out_doanh_so': tot_out_ds,
            'summary_out_tien_thue': tot_out_thue,
            'rate_check': {
                'diff_5_pct': diff_5_pct,
                'err_5_pct': err_5_pct,
                'err_10_pct': err_10_pct,
                'net_adj_38_37': ct38_val - ct37_val,
                'output_rate_error_count': len(output_rate_errors),
                'output_rate_errors': output_rate_errors,
            },
        }
