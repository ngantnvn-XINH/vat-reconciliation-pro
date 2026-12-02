# -*- coding: utf-8 -*-
"""
Module tải Hóa đơn điện tử trực tiếp từ Cổng HĐĐT Tổng cục Thuế (hoadondientu.gdt.gov.vn).

Đặc điểm kỹ thuật:
- Tích hợp OCR Worker cô lập (OcrWorkerClient) giải CAPTCHA SVG tự động.
- Hỗ trợ cả Hóa đơn điện tử thông thường (/query/invoices/...) và Hóa đơn Máy tính tiền (/sco-query/invoices/...).
- Tự động chia nhỏ khoảng ngày theo từng tháng dương lịch & phân trang cursor (state).
- Tự động retry khi lỗi CAPTCHA/OCR chưa đủ ký tự, và tự đăng nhập lại 1 lần khi gặp 401/403 hết phiên.
- Xuất ra file Excel chuẩn tương thích trực tiếp với ExcelNormalizer của vat_reconciliation_pro.
"""

import calendar
import datetime
import time
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import requests

from ocr_worker import OcrWorkerClient


BASE_URL = "https://hoadondientu.gdt.gov.vn:30000"

DEFAULT_HEADERS = {
    "Accept": "application/json, text/plain, */*",
    "Content-Type": "application/json",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Origin": "https://hoadondientu.gdt.gov.vn",
    "Referer": "https://hoadondientu.gdt.gov.vn/",
}


def split_date_ranges(start_date: datetime.date, end_date: datetime.date) -> List[Tuple[datetime.date, datetime.date]]:
    """Chia khoảng thời gian [start_date, end_date] thành từng đoạn tối đa 1 tháng dương lịch."""
    if start_date > end_date:
        raise ValueError("Ngày bắt đầu không được lớn hơn ngày kết thúc.")
    ranges: List[Tuple[datetime.date, datetime.date]] = []
    cur = start_date
    while cur <= end_date:
        last_day = calendar.monthrange(cur.year, cur.month)[1]
        month_end = datetime.date(cur.year, cur.month, last_day)
        chunk_end = min(month_end, end_date)
        ranges.append((cur, chunk_end))
        cur = chunk_end + datetime.timedelta(days=1)
    return ranges


def _fmt_gdt_date(d: datetime.date, end_of_day: bool = False) -> str:
    return d.strftime("%d/%m/%Y") + ("T23:59:59" if end_of_day else "T00:00:00")


def _extract_invoice_row(inv: Dict[str, Any], source_label: str, direction: str) -> Dict[str, Any]:
    """Chuẩn hóa 1 bản ghi JSON hóa đơn GDT thành dict phẳng."""
    tthai_map = {
        1: "Hóa đơn mới",
        2: "Hóa đơn thay thế",
        3: "Hóa đơn điều chỉnh",
        4: "Hóa đơn đã bị thay thế",
        5: "Hóa đơn đã bị điều chỉnh",
        6: "Hóa đơn đã bị xóa bỏ/hủy",
    }
    tthai_code = inv.get("tthai")
    tthai_text = tthai_map.get(tthai_code, str(tthai_code or ""))
    return {
        "khmshdon": inv.get("khmshdon", ""),
        "khhdon": inv.get("khhdon", ""),
        "shdon": inv.get("shdon", ""),
        "tdlap": str(inv.get("tdlap", ""))[:10],
        "nbmst": inv.get("nbmst", ""),
        "nbten": inv.get("nbten", ""),
        "nbdchi": inv.get("nbdchi", ""),
        "nmmst": inv.get("nmmst", ""),
        "nmten": inv.get("nmten", ""),
        "nmdchi": inv.get("nmdchi", ""),
        "tgtcthue": float(inv.get("tgtcthue") or 0),
        "tgtthue": float(inv.get("tgtthue") or 0),
        "tgtttbso": float(inv.get("tgtttbso") or 0),
        "dvtte": inv.get("dvtte") or "VND",
        "tgia": float(inv.get("tgia") or 1),
        "tthai": tthai_text,
        "ttxly": inv.get("ttxly", ""),
        "nguon": source_label,
        "loai": "Mua vào" if direction == "purchase" else "Bán ra",
    }


class HddtDownloader:
    """Client tải Hóa đơn điện tử từ hoadondientu.gdt.gov.vn."""

    def __init__(
        self,
        base_url: str = BASE_URL,
        ocr_client: Optional[OcrWorkerClient] = None,
        session: Optional[requests.Session] = None,
        timeout: int = 20,
    ):
        self.base_url = base_url.rstrip("/")
        self.ocr_client = ocr_client or OcrWorkerClient()
        self.session = session or requests.Session()
        self.session.headers.update(DEFAULT_HEADERS)
        self.timeout = timeout
        self.token: Optional[str] = None
        self._username: Optional[str] = None
        self._password: Optional[str] = None

    def fetch_captcha(self) -> Tuple[str, str]:
        """Lấy cặp (key, content_svg) từ Cổng HĐĐT."""
        resp = self.session.get(f"{self.base_url}/captcha", timeout=self.timeout)
        resp.raise_for_status()
        data = resp.json()
        return str(data.get("key", "")), str(data.get("content", ""))

    def login(
        self,
        username: str,
        password: str,
        max_captcha_retries: int = 6,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> str:
        """Đăng nhập Cổng HĐĐT, tự động giải CAPTCHA và retry nếu sai mã."""
        if not username or not password:
            raise ValueError("Vui lòng nhập đầy đủ Tên đăng nhập (MST) và Mật khẩu.")

        self._username = username.strip()
        self._password = password
        last_err = "Không đăng nhập được"

        for attempt in range(1, max_captcha_retries + 1):
            ckey, svg_content = self.fetch_captcha()
            cvalue = self.ocr_client.solve_captcha(svg_content, alnum_only=True)
            if len(cvalue) < 4:
                last_err = f"OCR đọc CAPTCHA chưa đủ ký tự ({cvalue!r})"
                if on_log:
                    on_log(f"[*] Lần {attempt}/{max_captcha_retries}: {last_err}, thử lại...")
                continue

            payload = {
                "username": self._username,
                "password": self._password,
                "ckey": ckey,
                "cvalue": cvalue,
            }
            resp = self.session.post(
                f"{self.base_url}/security-taxpayer/authenticate",
                json=payload,
                timeout=self.timeout,
            )
            if resp.status_code == 200:
                data = resp.json()
                token = data.get("token")
                if token:
                    self.token = str(token)
                    self.session.headers["Authorization"] = f"Bearer {self.token}"
                    if on_log:
                        on_log(f"[+] Đăng nhập HĐĐT thành công (lần {attempt}, CAPTCHA: {cvalue}).")
                    return self.token
            try:
                msg = resp.json().get("message", resp.text)
            except Exception:
                msg = resp.text
            last_err = f"HTTP {resp.status_code}: {msg}"
            if on_log:
                on_log(f"[!] Lần {attempt}/{max_captcha_retries} thất bại: {last_err}")
            if "mật khẩu" in str(msg).lower() or "tài khoản" in str(msg).lower():
                break
            time.sleep(0.4)

        raise RuntimeError(f"Đăng nhập HĐĐT thất bại sau {max_captcha_retries} lần: {last_err}")

    def _request_with_reauth(self, method: str, url: str, **kwargs: Any) -> requests.Response:
        """Gọi API có token; nếu 401/403 do hết phiên thì tự đăng nhập lại 1 lần."""
        resp = self.session.request(method, url, timeout=self.timeout, **kwargs)
        if resp.status_code in (401, 403) and self._username and self._password:
            try:
                body_msg = resp.text.lower()
            except Exception:
                body_msg = ""
            # Nếu không phải thông báo cấm quyền vĩnh viễn -> thử đăng nhập lại 1 lần
            if "không có quyền" not in body_msg:
                self.login(self._username, self._password)
                resp = self.session.request(method, url, timeout=self.timeout, **kwargs)
        return resp

    def query_invoices_chunk(
        self,
        direction: str,
        start_date: datetime.date,
        end_date: datetime.date,
        is_sco: bool = False,
        page_size: int = 50,
    ) -> List[Dict[str, Any]]:
        """Tải toàn bộ các trang hóa đơn trong 1 khoảng ngày (<= 1 tháng)."""
        if not self.token:
            raise RuntimeError("Chưa đăng nhập Cổng HĐĐT.")

        prefix = "sco-query" if is_sco else "query"
        endpoint = f"{self.base_url}/{prefix}/invoices/{direction}"
        source_label = "HĐĐT MTT (POS)" if is_sco else "HĐĐT GDT"

        search_expr = f"tdlap=ge={_fmt_gdt_date(start_date)};tdlap=le={_fmt_gdt_date(end_date, end_of_day=True)}"
        rows: List[Dict[str, Any]] = []
        state: Optional[str] = None

        while True:
            params: Dict[str, Any] = {
                "sort": "tdlap:desc,khmshdon:asc,shdon:desc",
                "size": page_size,
                "search": search_expr,
            }
            if state:
                params["state"] = state

            resp = self._request_with_reauth("GET", endpoint, params=params)
            if resp.status_code == 404:
                break
            resp.raise_for_status()
            data = resp.json()
            datas = data.get("datas") or []
            for inv in datas:
                rows.append(_extract_invoice_row(inv, source_label=source_label, direction=direction))

            state = data.get("state")
            if not state or not datas:
                break

        return rows

    def download_invoices(
        self,
        direction: str,
        start_date: datetime.date,
        end_date: datetime.date,
        include_sco: bool = True,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> List[Dict[str, Any]]:
        """Tải toàn bộ hóa đơn (mua vào hoặc bán ra) trên nhiều tháng."""
        chunks = split_date_ranges(start_date, end_date)
        all_rows: List[Dict[str, Any]] = []
        for idx, (d1, d2) in enumerate(chunks, 1):
            if on_log:
                on_log(f"[*] Đang tải {direction} kỳ {idx}/{len(chunks)}: {d1:%d/%m/%Y} -> {d2:%d/%m/%Y}...")
            std_rows = self.query_invoices_chunk(direction, d1, d2, is_sco=False)
            all_rows.extend(std_rows)
            if include_sco:
                sco_rows = self.query_invoices_chunk(direction, d1, d2, is_sco=True)
                all_rows.extend(sco_rows)
        if on_log:
            on_log(f"[+] Hoàn tất tải {direction}: tổng {len(all_rows)} hóa đơn.")
        return all_rows

    @staticmethod
    def export_to_excel(rows: List[Dict[str, Any]], output_path: str, title_label: str = "BẢNG KÊ HÓA ĐƠN ĐIỆN TỬ TẢI TỪ CỔNG GDT") -> str:
        """Xuất danh sách hóa đơn đã tải ra file Excel chuẩn tương thích ExcelNormalizer."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DanhSachHoaDon"
        ws.views.sheetView[0].showGridLines = True

        font_title = Font(name="Times New Roman", size=13, bold=True, color="1B365D")
        font_header = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        font_reg = Font(name="Times New Roman", size=11)
        fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        border_thin = Border(
            left=Side(style="thin", color="D9D9D9"),
            right=Side(style="thin", color="D9D9D9"),
            top=Side(style="thin", color="D9D9D9"),
            bottom=Side(style="thin", color="D9D9D9"),
        )

        ws.merge_cells("A1:Q1")
        ws["A1"] = title_label
        ws["A1"].font = font_title
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 26

        headers = [
            "STT", "Ký hiệu mẫu số", "Ký hiệu hóa đơn", "Số hóa đơn", "Ngày lập",
            "MST người bán", "Tên người bán", "MST người mua", "Tên người mua",
            "Tổng tiền chưa thuế", "Tổng tiền thuế", "Tổng tiền thanh toán",
            "Đơn vị tiền tệ", "Tỷ giá", "Trạng thái hóa đơn", "Nguồn dữ liệu", "Loại",
        ]
        ws.row_dimensions[3].height = 26
        for col_idx, h in enumerate(headers, 1):
            c = ws.cell(row=3, column=col_idx, value=h)
            c.font = font_header
            c.fill = fill_header
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_thin

        for i, r in enumerate(rows, 1):
            row_idx = 3 + i
            vals = [
                i, r.get("khmshdon", ""), r.get("khhdon", ""), r.get("shdon", ""), r.get("tdlap", ""),
                r.get("nbmst", ""), r.get("nbten", ""), r.get("nmmst", ""), r.get("nmten", ""),
                r.get("tgtcthue", 0), r.get("tgtthue", 0), r.get("tgtttbso", 0),
                r.get("dvtte", "VND"), r.get("tgia", 1), r.get("tthai", ""), r.get("nguon", ""), r.get("loai", ""),
            ]
            for col_idx, val in enumerate(vals, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = font_reg
                cell.border = border_thin
                if col_idx in (10, 11, 12):
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_idx in (1, 2, 3, 4, 5, 6, 8, 13):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        widths = [6, 14, 16, 14, 13, 16, 32, 16, 32, 18, 16, 18, 12, 10, 22, 16, 12]
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

        wb.save(output_path)
        return output_path
