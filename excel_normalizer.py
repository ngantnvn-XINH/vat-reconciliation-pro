# -*- coding: utf-8 -*-
"""
excel_normalizer.py
-------------------
Module chuẩn hóa thông minh mọi định dạng file Excel bảng kê hóa đơn / dữ liệu thuế:
- Hỗ trợ chọn 1 file, NHIỀU file cùng lúc, hoặc chọn CẢ THƯ MỤC (quét đệ quy thư mục con).
- Quét thông minh các sheet trong workbook:
  + Nếu chọn cùng 1 file Excel tổng hợp (như file Phân tích hoàn thuế có cả sheet Mua vào, Bán ra, Hải quan, Danh bạ),
    tự động lọc đúng sheet theo `invoice_side` ('in' = Mua vào, 'out' = Bán ra) để không bao giờ gộp nhầm sheet Bán ra vào Mua vào.
- Tự động loại bỏ Hóa đơn đã hủy, Hóa đơn đã bị xóa bỏ/hủy bỏ, Hóa đơn đã bị thay thế (lọc cả trên cột `Trạng thái hóa đơn` và `Kết quả kiểm tra hóa đơn`).
- Tự động quy đổi Ngoại tệ (USD, EUR, JPY...) sang VND theo cột `Đơn vị tiền tệ` và `Tỷ giá` trên HĐĐT TCT (hoặc tỷ giá ghi trong diễn giải).
- Tự động cộng gộp các hóa đơn có nhiều dòng mặt hàng (cùng Ký hiệu + Số HĐ + Ngày + MST trong cùng 1 sheet) thành 1 bản ghi hóa đơn tổng hợp trước khi đối chiếu với Bảng kê.
"""

import os
import re
import datetime
from typing import Dict, List, Any, Optional, Tuple, Union

from tabular_reader import read_tabular_sheets

# Từ khóa nhận diện các trường thông tin chuẩn (chữ thường)
COLUMN_KEYWORDS = {
    'ky_hieu': [
        'ký hiệu mẫu số hóa đơn-ký hiệu hóa đơn',
        'ký hiệu hoá đơn', 'ký hiệu hóa đơn', 'ky hieu hoa don', 'ký hiệu hđ', 'ky hieu hd', 
        'mẫu số - ký hiệu', 'ký hiệu', 'serial'
    ],
    'mau_so': [
        'ký hiệu mẫu số', 'mẫu số hóa đơn', 'mẫu số', 'mau so'
    ],
    'so_hd': [
        'số hoá đơn', 'số hóa đơn', 'so hoa don', 'số hđ', 'so hd', 'shđ', 'shd', 'inv no', 'invoice no', 'số cừ', 'so cu', 'số'
    ],
    'ngay_hd': [
        'ngày lập hóa đơn', 'ngày hóa đơn', 'ngay hoa don', 'ngày hđ', 'ngay hd', 'ngày lập', 'ngay lap', 
        'ngày phát hành', 'ngay phat hanh', 'ngày chứng từ', 'ngay chung tu', 'ngày, tháng, năm', 'inv date', 'date'
    ],
    'mst_ban': [
        'mst người bán/mst người xuất hàng', 'mã số thuế người bán', 'ma so thue nguoi ban',
        'mst người bán', 'mst ncc', 'mã số thuế ncc'
    ],
    'mst_mua': [
        'mst người mua/mst người nhận hàng', 'mã số thuế người mua', 'ma so thue nguoi mua',
        'mst người mua', 'mst khách hàng'
    ],
    'mst': [
        'mã số thuế người bán', 'ma so thue nguoi ban', 'mã số thuế người mua', 'ma so thue nguoi mua',
        'mst người bán/mst người xuất hàng', 'mst người mua/mst người nhận hàng',
        'mã số thuế', 'ma so thue', 'mst người bán', 'mst người mua', 'mst', 'tax code'
    ],
    'ten_ban': [
        'tên người bán/tên người xuất hàng', 'tên người bán', 'ten nguoi ban', 'tên nhà cung cấp', 'người bán'
    ],
    'ten_mua': [
        'tên người mua/tên người nhận hàng', 'tên người mua', 'ten nguoi mua', 'tên khách hàng', 'người mua'
    ],
    'ten_doi_tac': [
        'tên người bán', 'ten nguoi ban', 'tên người mua', 'ten nguoi mua', 
        'tên người bán/tên người xuất hàng', 'tên người mua/tên người nhận hàng',
        'tên đối tác', 'ten doi tac', 'tên nnt', 'ten nnt', 'tên đơn vị', 'ten don vi',
        'tên khách hàng', 'tên nhà cung cấp', 'người bán', 'người mua', 'tên cty', 'tên công ty', 'vendor', 'customer'
    ],
    'dien_giai': [
        'tên hàng hóa, dịch vụ', 'tên hàng hóa dịch vụ', 'ten hang hoa dich vu', 'tên hàng hóa-dịch vụ',
        'mặt hàng', 'mat hang', 'diễn giải', 'dien giai', 'nội dung', 'noi dung', 'mô tả 2', 'mô tả',
        'hàng hóa', 'hang hoa', 'description', 'item'
    ],
    'doanh_so': [
        'giá trị hhdv mua vào chưa có thuế', 'doanh số mua chưa có thuế', 'doanh số bán chưa có thuế',
        'tổng tiền chưa thuế', 'tong tien chua thue',
        'doanh số chưa thuế', 'doanh so chua thue', 'tiền hàng', 'tien hang', 'giá trị chưa thuế',
        'giá trị hhdv', 'doanh thu', 'doanh so mua', 'doanh số mua', 'doanh so', 'thành tiền', 'thanh tien', 'amount', 'net amount'
    ],
    'thue_suat': [
        'thuế suất thuế gtgt (%)', 'thuế suất (%)', 'thuế suất', 'thue suat', 'ts (%)', 'ts', 'vat rate', 'rate'
    ],
    'tien_thue': [
        'tổng tiền thuế', 'tong tien thue',
        'thuế gtgt', 'thue gtgt', 'tiền thuế gtgt', 'tien thue gtgt', 'tiền thuế', 'tien thue',
        'tiền thuế đang ghi', 'vat amount', 'vat'
    ],
    'tong_tien': [
        'tổng tiền thanh toán', 'tong tien thanh toan',
        'tổng cộng', 'tong cong', 'tổng thanh toán', 'tong thanh toan', 'tổng tiền', 'tong tien', 'total'
    ],
    'don_vi_tien_te': [
        'đơn vị tiền tệ', 'don vi tien te', 'loại tiền', 'loai tien', 'tiền tệ', 'currency'
    ],
    'ty_gia': [
        'tỷ giá', 'ty gia', 'tỉ giá', 'exchange rate', 'ex rate'
    ],
    'ky_ke_khai': [
        'kì kê khai', 'ki ke khai', 'kỳ kê khai', 'ky ke khai', 'note tháng/năm', 'note thang/nam',
        'kỳ thuế', 'ky thue', 'tháng/năm', 'thang/nam', 'period'
    ],
    'trang_thai_hd': [
        'trạng thái hóa đơn', 'trang thai hoa don', 'trạng thái hđ', 'tình trạng hóa đơn', 'trạng thái'
    ],
    'ket_qua_kiem_tra_hd': [
        'kết quả kiểm tra hóa đơn', 'ket qua kiem tra hoa don', 'kết quả kiểm tra'
    ]
}

SUPPORTED_TABULAR_EXTS = ('.xlsx', '.xls', '.csv')

# Các từ khóa trạng thái hóa đơn KHÔNG còn hiệu lực (Hủy / Xóa bỏ / Đã bị thay thế)
CANCELLED_OR_REPLACED_KEYWORDS = (
    'đã hủy', 'da huy',
    'hóa đơn hủy', 'hoa don huy',
    'hủy bỏ', 'huy bo',
    'xóa bỏ', 'xoa bo',
    'đã bị xóa', 'da bi xoa',
    'đã bị hủy', 'da bi huy',
    'đã bị thay thế', 'da bi thay the',
    'bị thay thế', 'bi thay the',
    'bị điều chỉnh',  # Lưu ý: 'Hóa đơn thay thế' là HĐ mới đang hiệu lực, còn 'Hóa đơn đã bị thay thế' là HĐ cũ hết hiệu lực
    'không còn giá trị',
)


def is_inactive_invoice_status(status_text: str, check_result_text: str = "") -> bool:
    """
    Kiểm tra xem hóa đơn có thuộc diện ĐÃ HỦY / XÓA BỎ / ĐÃ BỊ THAY THẾ hay không.
    Phân biệt rõ:
    - 'Hóa đơn mới', 'Hóa đơn thay thế', 'Hóa đơn điều chỉnh' -> ĐANG HIỆU LỰC (False)
    - 'Hóa đơn đã bị thay thế', 'Hóa đơn đã bị xóa bỏ/hủy bỏ', 'Hóa đơn đã hủy' -> HẾT HIỆU LỰC (True)
    """
    combined = f"{status_text or ''} | {check_result_text or ''}".strip().lower()
    if not combined or combined == '|':
        return False
    for kw in CANCELLED_OR_REPLACED_KEYWORDS:
        if kw in combined:
            return True
    return False


def should_skip_sheet_by_side(sheet_name: str, invoice_side: Optional[str]) -> bool:
    """
    Khi người dùng chọn 1 file Excel tổng hợp có nhiều sheet (VD: `HDDT VAO`, `HĐ DR`, `BK02`, `TO KHAI HQ`, `DANH BA`),
    lọc bỏ các sheet chắc chắn không thuộc chiều đang đối chiếu (`invoice_side`: 'in' hoặc 'out').
    """
    if not invoice_side:
        return False
    s = (sheet_name or "").strip().lower()

    # Luôn bỏ qua các sheet phi hóa đơn GTGT nội địa/HĐĐT trong file tổng hợp hoàn thuế
    non_invoice_sheets = (
        'danh ba', 'danh bạ', 'to khai hq', 'tờ khai hq', 'tk hai quan', 'hải quan',
        'bk02', 'loai hinh xk', 'pt len bb', 'nguon_phap_ly', 'tong_quan', 'can_kiem_tra'
    )
    if any(k in s for k in non_invoice_sheets):
        return True

    out_markers = ('ban ra', 'bán ra', 'đầu ra', 'dau ra', 'hđ dr', 'hd dr', 'hddt ra', 'bk br', 'bk ban')
    in_markers = ('mua vao', 'mua vào', 'đầu vào', 'dau vao', 'hddt vao', 'hđđt vào', 'ht1', 'bk mv', 'bk mua')

    if invoice_side == 'in':
        if any(m in s for m in out_markers):
            return True
    elif invoice_side == 'out':
        if any(m in s for m in in_markers):
            return True
    return False


def clean_str(val: Any) -> str:
    if val is None:
        return ''
    return str(val).strip()


def parse_number(val: Any) -> float:
    """Chuyển đổi số an toàn từ mọi dạng chuỗi hoặc số thực/nguyên"""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    is_neg = False
    if s.startswith('(') and s.endswith(')'):
        is_neg = True
        s = s[1:-1].strip()
    elif s.startswith('-'):
        is_neg = True
        s = s[1:].strip()
        
    s = re.sub(r'[^\d.,]', '', s)
    if not s:
        return 0.0
        
    if '.' in s and ',' in s:
        if s.rfind('.') > s.rfind(','):
            s = s.replace(',', '')
        else:
            s = s.replace('.', '').replace(',', '.')
    elif ',' in s:
        parts = s.split(',')
        if len(parts) > 2:
            s = s.replace(',', '')
        elif len(parts) == 2 and len(parts[1]) == 3:
            s = s.replace(',', '')
        else:
            s = s.replace(',', '.')
    elif '.' in s:
        parts = s.split('.')
        if len(parts) > 2:
            s = s.replace('.', '')
        elif len(parts) == 2 and len(parts[1]) == 3 and int(parts[0]) > 0:
            s = s.replace('.', '')
            
    try:
        num = float(s)
        return -num if is_neg else num
    except ValueError:
        return 0.0


def parse_date(val: Any) -> Tuple[Optional[datetime.date], str]:
    """
    Chuẩn hóa ngày về đối tượng datetime.date và chuỗi ISO YYYY-MM-DD.
    Hỗ trợ cả Excel serial number (vd: 44176 -> 2020-12-11).
    """
    if val is None:
        return None, ''
    if isinstance(val, datetime.datetime):
        return val.date(), val.date().isoformat()
    if isinstance(val, datetime.date):
        return val, val.isoformat()
        
    if isinstance(val, (int, float)):
        try:
            n = float(val)
            if 30000 <= n <= 60000:
                dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(n)))
                return dt, dt.isoformat()
        except Exception:
            pass
            
    s = str(val).strip()
    if not s:
        return None, ''
        
    if s.isdigit() and len(s) == 5:
        n = int(s)
        if 30000 <= n <= 60000:
            dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=n)
            return dt, dt.isoformat()
            
    date_formats = [
        '%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d', '%Y/%m/%d',
        '%d/%m/%y', '%d-%m-%y', '%d.%m.%Y', '%d.%m.%y',
        '%Y%m%d'
    ]
    s_clean = s.split(' ')[0].strip()
    for fmt in date_formats:
        try:
            dt = datetime.datetime.strptime(s_clean, fmt).date()
            return dt, dt.isoformat()
        except ValueError:
            continue
            
    m = re.search(r'(\d{1,2})[/-](\d{1,2})[/-](\d{4})', s)
    if m:
        try:
            day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
            dt = datetime.date(year, month, day)
            return dt, dt.isoformat()
        except ValueError:
            pass
            
    return None, s


def parse_tax_rate(val: Any) -> Tuple[float, str]:
    if val is None:
        return 0.1, '10%'
    s = str(val).strip().upper()
    if not s:
        return 0.1, '10%'
    if 'KCT' in s or 'KHÔNG CHỊU THUẾ' in s or 'KHONG CHIU THUE' in s:
        return -1.0, 'KCT'
    if 'KKT' in s or 'KHÔNG KÊ KHAI' in s or 'KHÔNG TÍNH THUẾ' in s or 'KHONG KE KHAI' in s:
        return -2.0, 'KKT'
    if '0%' in s or s == '0':
        return 0.0, '0%'
        
    num = parse_number(s)
    if num >= 1.0:
        if 7.5 <= num <= 8.5:
            return 0.08, '8%'
        if 9.5 <= num <= 10.5:
            return 0.10, '10%'
        if 4.5 <= num <= 5.5:
            return 0.05, '5%'
        return num / 100.0, f'{num:.1f}%'
    else:
        if 0.075 <= num <= 0.085:
            return 0.08, '8%'
        if 0.095 <= num <= 0.105:
            return 0.10, '10%'
        if 0.045 <= num <= 0.055:
            return 0.05, '5%'
        if num == 0.0:
            return 0.0, '0%'
        return num, f'{num*100:.1f}%'


def clean_invoice_num(val: Any) -> str:
    if val is None:
        return ''
    s = str(val).strip()
    if re.fullmatch(r'\d+\.0', s):
        s = s[:-2]
    return s


def normalize_mst(val: Any) -> str:
    """
    Chuẩn hóa MST (học từ công thức TCUU_TT_USER_011026):
    - Xử lý MST bị Excel cắt mất số 0 ở đầu:
      + 9 chữ số -> '0' + 9 số (10 số)
      + 10 chữ số -> giữ nguyên
      + 12 chữ số (không bắt đầu bằng '0') -> '0' + 9 số + '-' + 3 số cuối (14 ký tự)
      + 13 chữ số -> 10 số + '-' + 3 số cuối (14 ký tự)
      + Đã có dạng 10-3 (14 ký tự) -> giữ nguyên
    """
    if val is None:
        return ''
    s = str(val).strip().replace(' ', '')
    if not s:
        return ''
    if re.fullmatch(r'\d+\.0', s):
        s = s[:-2]
    digits = re.sub(r'\D', '', s)
    if not digits:
        return s
    if len(digits) == 9:
        return '0' + digits
    if len(digits) == 10:
        return digits
    if len(digits) == 12 and not digits.startswith('0'):
        return f"0{digits[:9]}-{digits[9:]}"
    if len(digits) == 13:
        return f"{digits[:10]}-{digits[10:]}"
    return s


def normalize_ky_hieu(ky_hieu: str, mau_so: str = "") -> str:
    """
    Chuẩn hóa ký hiệu hóa đơn để khớp giữa TCT ('1C24TAA') và Bảng kê nội bộ ('C24TAA' + mẫu số '1'):
    - Bỏ dấu gạch chéo '/' hoặc gạch ngang '-' (VD: 'GN/21E' -> 'GN21E')
    - Nếu ký hiệu bắt đầu bằng 'C' hoặc 'K' (6 ký tự, thiếu số '1' hoặc '2' mẫu số ở đầu) và có mẫu số '1'/'2' -> ghép mẫu số vào.
    """
    kh = re.sub(r'[\s/\-_]', '', str(ky_hieu or '').strip().upper())
    ms = str(mau_so or '').strip()
    if re.fullmatch(r'\d+\.0', ms):
        ms = ms[:-2]
    if kh and len(kh) == 6 and kh[0] in ('C', 'K') and ms in ('1', '2'):
        kh = ms + kh
    return kh


def detect_headers(rows: List[List[Any]]) -> Tuple[int, Dict[str, int], int]:
    """
    Tự động dò dòng tiêu đề:
    Thử kiểm tra cả dòng đơn, ghép 2 dòng liên tiếp (r, r+1) và ghép 2 dòng cách 1 dòng trống (r, r+2 - như Book1 Sheet1).
    Trả về: (data_start_row, best_mapping, best_score)
    """
    best_score = -1
    best_data_start = 1
    best_mapping: Dict[str, int] = {}
    
    max_scan = min(25, len(rows))
    for r in range(max_scan):
        curr_row = [re.sub(r'\s+', ' ', clean_str(c).lower()) for c in rows[r]]
        if not any(curr_row):
            continue

        # Các ứng viên dòng tiêu đề phụ bên dưới (dòng liền kề r+1 hoặc cách 1 dòng trống r+2)
        candidate_modes = [('single', r, [])]
        if r + 1 < len(rows):
            r1 = [re.sub(r'\s+', ' ', clean_str(c).lower()) for c in rows[r + 1]]
            candidate_modes.append(('double_1', r + 1, r1))
        if r + 2 < len(rows):
            r2 = [re.sub(r'\s+', ' ', clean_str(c).lower()) for c in rows[r + 2]]
            candidate_modes.append(('double_2', r + 2, r2))

        for mode_name, last_hdr_row, sub_row in candidate_modes:
            mapping: Dict[str, int] = {}
            col_assigned = set()
            num_cols = max(len(curr_row), len(sub_row)) if sub_row else len(curr_row)

            priority_fields = [
                'ky_hieu', 'mau_so', 'so_hd', 'ngay_hd', 'doanh_so', 'tien_thue',
                'don_vi_tien_te', 'ty_gia', 'trang_thai_hd', 'ket_qua_kiem_tra_hd',
                'mst_ban', 'mst_mua', 'mst', 'ten_ban', 'ten_mua', 'ten_doi_tac',
                'dien_giai', 'thue_suat', 'tong_tien', 'ky_ke_khai'
            ]

            for field in priority_fields:
                kw_list = COLUMN_KEYWORDS[field]
                # Ưu tiên 1: Khớp chính xác (kw == target) trên tất cả các cột trước
                found_col = None
                for col_idx in range(num_cols):
                    if col_idx in col_assigned:
                        continue
                    c1 = curr_row[col_idx] if col_idx < len(curr_row) else ''
                    c2 = sub_row[col_idx] if (sub_row and col_idx < len(sub_row)) else ''
                    targets = [t for t in (f"{c1} {c2}".strip(), c2, c1) if t]
                    for kw in kw_list:
                        if any(kw == t for t in targets):
                            found_col = col_idx
                            break
                    if found_col is not None:
                        break

                # Ưu tiên 2: Khớp chứa cụm từ khóa (kw in target) với từ khóa dài >= 4 ký tự
                if found_col is None:
                    for col_idx in range(num_cols):
                        if col_idx in col_assigned:
                            continue
                        c1 = curr_row[col_idx] if col_idx < len(curr_row) else ''
                        c2 = sub_row[col_idx] if (sub_row and col_idx < len(sub_row)) else ''
                        targets = [t for t in (f"{c1} {c2}".strip(), c2, c1) if t]
                        for kw in kw_list:
                            if len(kw) < 3:
                                continue
                            if any(kw == t or t.startswith(kw) or kw in t for t in targets):
                                found_col = col_idx
                                break
                        if found_col is not None:
                            break

                if found_col is not None:
                    mapping[field] = found_col
                    col_assigned.add(found_col)

            score = 0
            if 'so_hd' in mapping: score += 4
            if 'ngay_hd' in mapping: score += 4
            if 'doanh_so' in mapping: score += 4
            if 'tien_thue' in mapping: score += 4
            if 'ky_hieu' in mapping: score += 2
            if 'mst' in mapping or 'mst_ban' in mapping or 'mst_mua' in mapping: score += 2
            if 'dien_giai' in mapping: score += 2
            if 'thue_suat' in mapping: score += 1
            if 'trang_thai_hd' in mapping: score += 2
            if 'don_vi_tien_te' in mapping: score += 1
            if 'ty_gia' in mapping: score += 1

            if score > best_score:
                best_score = score
                best_data_start = last_hdr_row + 1
                best_mapping = mapping

    # Nếu dòng ngay sau header là dòng đánh số thứ tự cột (1, 2, 3, 4, 5...) theo mẫu 01-1/HT thì nhảy qua
    if best_data_start < len(rows):
        check_r = [clean_str(c) for c in rows[best_data_start] if c is not None and clean_str(c) != '']
        if len(check_r) >= 5 and all(c.isdigit() for c in check_r[:6]):
            best_data_start += 1

    return best_data_start, best_mapping, best_score


def resolve_input_paths(
    path_or_paths: Union[str, List[str]],
    extensions: Tuple[str, ...] = SUPPORTED_TABULAR_EXTS
) -> List[str]:
    if not path_or_paths:
        return []
    if isinstance(path_or_paths, str):
        raw_items = [p.strip() for p in re.split(r'[;\n]+', path_or_paths) if p.strip()]
    else:
        raw_items = [str(p).strip() for p in path_or_paths if str(p).strip()]

    resolved: List[str] = []
    seen = set()
    exts_lower = tuple(e.lower() for e in extensions)

    for item in raw_items:
        if os.path.isfile(item):
            ap = os.path.abspath(item)
            if ap not in seen:
                seen.add(ap)
                resolved.append(ap)
        elif os.path.isdir(item):
            for root_dir, _, files in os.walk(item):
                for fn in sorted(files):
                    if fn.startswith('~$'):
                        continue
                    if fn.lower().endswith(exts_lower):
                        ap = os.path.abspath(os.path.join(root_dir, fn))
                        if ap not in seen:
                            seen.add(ap)
                            resolved.append(ap)
    return resolved


class ExcelNormalizer:
    @staticmethod
    def _normalize_rows(
        all_raw_rows: List[List[Any]],
        source_file: str = "",
        source_sheet: str = "",
        invoice_side: Optional[str] = None,
        aggregate_same_invoice: bool = True
    ) -> List[Dict[str, Any]]:
        if not all_raw_rows:
            return []
            
        start_row, col_map, score = detect_headers(all_raw_rows)
        if score < 6 or ('so_hd' not in col_map and 'doanh_so' not in col_map):
            return []

        # Xác định cột MST đối tác và Tên đối tác phù hợp theo chiều Mua vào ('in') hay Bán ra ('out')
        if invoice_side == 'in':
            mst_col = col_map.get('mst_ban', col_map.get('mst', col_map.get('mst_mua')))
            ten_col = col_map.get('ten_ban', col_map.get('ten_doi_tac', col_map.get('ten_mua')))
        elif invoice_side == 'out':
            mst_col = col_map.get('mst_mua', col_map.get('mst', col_map.get('mst_ban')))
            ten_col = col_map.get('ten_mua', col_map.get('ten_doi_tac', col_map.get('ten_ban')))
        else:
            mst_col = col_map.get('mst', col_map.get('mst_ban', col_map.get('mst_mua')))
            ten_col = col_map.get('ten_doi_tac', col_map.get('ten_ban', col_map.get('ten_mua')))

        if mst_col is not None:
            col_map['mst_effective'] = mst_col
        if ten_col is not None:
            col_map['ten_effective'] = ten_col

        normalized_records: List[Dict[str, Any]] = []
        skipped_cancelled = 0
        converted_fx_count = 0

        for r_idx in range(start_row, len(all_raw_rows)):
            row = all_raw_rows[r_idx]
            if not row or not any(row):
                continue
                
            def get_val(f_name):
                idx = col_map.get(f_name)
                if idx is not None and idx < len(row):
                    return row[idx]
                return None
                
            so_hd_raw = get_val('so_hd')
            ngay_hd_raw = get_val('ngay_hd')
            doanh_so_raw = get_val('doanh_so')
            tien_thue_raw = get_val('tien_thue')
            
            first_cols_text = ' '.join([str(c or '').lower() for c in row[:6]])
            if any(kw in first_cols_text for kw in ['tổng cộng', 'tong cong', 'tổng số', 'tong so', 'tổng tiền', 'cộng nhóm']):
                continue
                
            # 1. LỌC HÓA ĐƠN HỦY / XÓA BỎ / ĐÃ BỊ THAY THẾ
            trang_thai_hd = clean_str(get_val('trang_thai_hd'))
            ket_qua_kt = clean_str(get_val('ket_qua_kiem_tra_hd'))
            if is_inactive_invoice_status(trang_thai_hd, ket_qua_kt):
                skipped_cancelled += 1
                continue

            so_hd = clean_invoice_num(so_hd_raw)
            dt_obj, dt_str = parse_date(ngay_hd_raw)
            doanh_so = parse_number(doanh_so_raw)
            tien_thue = parse_number(tien_thue_raw)
            
            if not so_hd and not dt_str and doanh_so == 0 and tien_thue == 0:
                continue
            if not so_hd and not dt_str:
                continue
                
            mst = normalize_mst(get_val('mst_effective'))
            ten_dt = clean_str(get_val('ten_effective'))
            dien_giai = clean_str(get_val('dien_giai'))
            ky_hieu = normalize_ky_hieu(clean_str(get_val('ky_hieu')), clean_str(get_val('mau_so')))
            
            raw_ts = get_val('thue_suat')
            ts_float, ts_text = parse_tax_rate(raw_ts)
            ky_ke_khai_raw = clean_str(get_val('ky_ke_khai'))
            ky_ke_khai_explicit = bool(ky_ke_khai_raw)
            ky_ke_khai = ky_ke_khai_raw
            
            if not ky_ke_khai and dt_obj:
                ky_ke_khai = f"T{dt_obj.month:02d}/{dt_obj.year}"

            # 2. QUY ĐỔI NGOẠI TỆ (USD / EUR / JPY...) SANG VND THEO TỶ GIÁ TRÊN HÓA ĐƠN
            curr_unit = clean_str(get_val('don_vi_tien_te')).upper()
            ty_gia = parse_number(get_val('ty_gia'))
            orig_currency = curr_unit or 'VND'
            orig_doanh_so = doanh_so

            if curr_unit and curr_unit not in ('VND', 'VNĐ', 'ĐỒNG', '') and ty_gia > 1.0:
                doanh_so = round(doanh_so * ty_gia)
                tien_thue = round(tien_thue * ty_gia)
                converted_fx_count += 1
                dien_giai = f"[{curr_unit} {orig_doanh_so:,.2f} x TG {ty_gia:,.0f}] {dien_giai}".strip()
            elif not curr_unit and ty_gia > 100.0 and 0 < doanh_so < 10000000:
                doanh_so = round(doanh_so * ty_gia)
                tien_thue = round(tien_thue * ty_gia)
                converted_fx_count += 1
                dien_giai = f"[Ngoại tệ {orig_doanh_so:,.2f} x TG {ty_gia:,.0f}] {dien_giai}".strip()

            # Khi file không có cột Tiền thuế GTGT riêng (chỉ có cột Thành tiền + cột Thuế suất %):
            # Tính tiền thuế của từng dòng = round(doanh_so * ts_float) trước khi gộp nhiều dòng mặt hàng cùng HĐ
            has_tien_thue_col = ('tien_thue' in col_map)
            if raw_ts is None or str(raw_ts).strip() == '':
                if doanh_so > 0 and tien_thue > 0:
                    ratio = tien_thue / doanh_so
                    if 0.075 <= ratio <= 0.085:
                        ts_float, ts_text = 0.08, '8%'
                    elif 0.045 <= ratio <= 0.055:
                        ts_float, ts_text = 0.05, '5%'
                    elif 0.095 <= ratio <= 0.105:
                        ts_float, ts_text = 0.10, '10%'
                elif doanh_so > 0 and tien_thue == 0:
                    ts_float, ts_text = 0.0, '0%'
            elif (not has_tien_thue_col or tien_thue == 0) and doanh_so > 0 and ts_float > 0:
                tien_thue = round(doanh_so * ts_float)
                
            rec = {
                'row_index': r_idx + 1,
                'source_file': source_file,
                'source_sheet': source_sheet,
                'so_hd': so_hd,
                'ky_hieu': ky_hieu,
                'ngay_hd': dt_str,
                'ngay_hd_date': dt_obj,
                'mst': mst,
                'ten_doi_tac': ten_dt,
                'dien_giai': dien_giai,
                'doanh_so': doanh_so,
                'thue_suat_float': ts_float,
                'thue_suat_text': ts_text,
                'tien_thue': tien_thue,
                'tong_tien': doanh_so + tien_thue,
                'ky_ke_khai': ky_ke_khai,
                'ky_ke_khai_explicit': ky_ke_khai_explicit,
                'trang_thai_hd': trang_thai_hd,
                'currency': orig_currency,
                'ty_gia': ty_gia if ty_gia > 0 else 1.0,
            }
            normalized_records.append(rec)

        # 3. GỘP CÁC DÒNG MẶT HÀNG CÙNG 1 HÓA ĐƠN (khi file xuất chi tiết từng dòng hàng hóa của cùng 1 số HĐ)
        if aggregate_same_invoice and len(normalized_records) > 1:
            grouped: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
            order_keys: List[Tuple[str, str, str, str]] = []
            for rec in normalized_records:
                so_clean = str(rec.get('so_hd', '')).strip().lstrip('0') or '0'
                kh_clean = str(rec.get('ky_hieu', '')).strip().upper()
                ngay_clean = str(rec.get('ngay_hd', '')).strip()
                mst_clean = str(rec.get('mst', '')).strip()
                g_key = (kh_clean, so_clean, ngay_clean, mst_clean)
                if g_key not in grouped:
                    grouped[g_key] = dict(rec)
                    order_keys.append(g_key)
                else:
                    existing = grouped[g_key]
                    existing['doanh_so'] = round(existing['doanh_so'] + rec['doanh_so'], 2)
                    existing['tien_thue'] = round(existing['tien_thue'] + rec['tien_thue'], 2)
                    existing['tong_tien'] = existing['doanh_so'] + existing['tien_thue']
                    if rec['dien_giai'] and rec['dien_giai'] not in existing['dien_giai']:
                        if len(existing['dien_giai']) < 250:
                            existing['dien_giai'] = f"{existing['dien_giai']}; {rec['dien_giai']}".strip('; ')
            normalized_records = [grouped[k] for k in order_keys]

        return normalized_records

    @staticmethod
    def normalize_invoice_sheet(
        file_path: str,
        sheet_name: Optional[str] = None,
        invoice_side: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        sheets_dict = read_tabular_sheets(file_path)
        fname = os.path.basename(file_path)
        if not sheets_dict:
            return []

        if sheet_name and sheet_name in sheets_dict:
            return ExcelNormalizer._normalize_rows(
                sheets_dict[sheet_name], fname, sheet_name, invoice_side=invoice_side
            )

        all_records: List[Dict[str, Any]] = []
        for sname, rows in sheets_dict.items():
            if should_skip_sheet_by_side(sname, invoice_side):
                continue
            recs = ExcelNormalizer._normalize_rows(
                rows, fname, sname, invoice_side=invoice_side
            )
            all_records.extend(recs)
        return all_records

    @staticmethod
    def normalize_multiple_sources(
        path_or_paths: Union[str, List[str]],
        deduplicate: bool = True,
        invoice_side: Optional[str] = None,
        log_fn=None
    ) -> List[Dict[str, Any]]:
        files = resolve_input_paths(path_or_paths, SUPPORTED_TABULAR_EXTS)
        all_records: List[Dict[str, Any]] = []

        for fp in files:
            fname = os.path.basename(fp)
            try:
                recs = ExcelNormalizer.normalize_invoice_sheet(fp, invoice_side=invoice_side)
                if log_fn:
                    log_fn(f"   + File [{fname}]: nạp {len(recs):,} hóa đơn hợp lệ (đã lọc HĐ hủy/thay thế & quy đổi tỷ giá).")
                all_records.extend(recs)
            except Exception as e:
                if log_fn:
                    log_fn(f"   [!] Bỏ qua file [{fname}] do lỗi đọc: {e}")

        if not deduplicate or not all_records:
            return all_records

        unique_records: List[Dict[str, Any]] = []
        seen_cross_file = set()
        seen_cross_file_origin: Dict[Any, Tuple[str, str]] = {}
        for rec in all_records:
            sig = (
                str(rec.get('ky_hieu', '')).strip().upper(),
                str(rec.get('so_hd', '')).strip().lstrip('0') or '0',
                str(rec.get('ngay_hd', '')).strip(),
                str(rec.get('mst', '')).strip(),
                round(float(rec.get('doanh_so', 0)), 2),
                round(float(rec.get('tien_thue', 0)), 2),
            )
            origin = (rec.get('source_file', ''), rec.get('source_sheet', ''))
            if sig in seen_cross_file and seen_cross_file_origin.get(sig) != origin:
                continue
            if sig not in seen_cross_file:
                seen_cross_file.add(sig)
                seen_cross_file_origin[sig] = origin
            unique_records.append(rec)

        return unique_records
