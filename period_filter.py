# -*- coding: utf-8 -*-
"""
period_filter.py
----------------
Module chọn kỳ tính thuế, lọc đúng kỳ (Tháng / Quý / Năm / Khoảng ngày / Nhiều kỳ / Tự động khớp kỳ XML),
phát hiện sớm lệch kỳ giữa các nguồn (HĐĐT TCT vs Bảng kê Nội bộ vs Tờ khai 01/GTGT),
và tổng hợp bảng đối chiếu đúng kỳ theo từng kỳ riêng biệt.
"""

import calendar
import datetime
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple


MIN_SELECTABLE_YEAR = 2010


def get_selectable_years(
    start_year: int = MIN_SELECTABLE_YEAR,
    end_year: Optional[int] = None,
) -> List[int]:
    """Trả về danh sách các năm hợp lệ từ 2010 đến năm hiện tại."""
    max_y = end_year if end_year is not None else datetime.date.today().year
    if max_y < start_year:
        max_y = start_year
    return list(range(start_year, max_y + 1))


def _last_day_of_month(year: int, month: int) -> datetime.date:
    return datetime.date(year, month, calendar.monthrange(year, month)[1])


def parse_date_input(val: Any) -> Optional[datetime.date]:
    """Chuyển đổi chuỗi ngày (DD/MM/YYYY, YYYY-MM-DD, DD-MM-YYYY, date/datetime) sang datetime.date."""
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def date_to_month_key(d: datetime.date) -> str:
    return f"{d.month:02d}/{d.year}"


def date_to_quarter_key(d: datetime.date) -> str:
    q = (d.month - 1) // 3 + 1
    return f"Q{q}/{d.year}"


def parse_period_token(token: str) -> Optional[Dict[str, Any]]:
    """
    Phân tích chuỗi kỳ tính thuế bất kỳ thành chuẩn có khoảng ngày [start, end]:
    - Tháng: '07/2024', '7/2024', 'T07/2024', 'Tháng 07/2024', '2024-07'
    - Quý:   'Q1/2024', 'Q01/2024', 'Quý 1/2024', '2024-Q1'
    - Năm:   '2024', 'Năm 2024'
    """
    raw = str(token or "").strip()
    if not raw:
        return None
    s = raw.upper()

    # Dạng Quý: Q1/2024, Quý 1/2024, Q01-2024
    m_q = re.fullmatch(r"(?:QUÝ|QUY|Q)\s*0?([1-4])\s*[/\-]\s*(\d{4})", s)
    if not m_q:
        m_q2 = re.fullmatch(r"(\d{4})\s*[/\-]\s*(?:QUÝ|QUY|Q)\s*0?([1-4])", s)
        if m_q2:
            y, q = int(m_q2.group(1)), int(m_q2.group(2))
            start_m = (q - 1) * 3 + 1
            end_m = start_m + 2
            return {
                "key": f"Q{q}/{y}",
                "kind": "quarter",
                "year": y,
                "num": q,
                "start": datetime.date(y, start_m, 1),
                "end": _last_day_of_month(y, end_m),
                "sort_key": (y, 30 + q),
            }
    else:
        q, y = int(m_q.group(1)), int(m_q.group(2))
        start_m = (q - 1) * 3 + 1
        end_m = start_m + 2
        return {
            "key": f"Q{q}/{y}",
            "kind": "quarter",
            "year": y,
            "num": q,
            "start": datetime.date(y, start_m, 1),
            "end": _last_day_of_month(y, end_m),
            "sort_key": (y, 30 + q),
        }

    # Dạng Tháng: 07/2024, T07/2024, Tháng 7/2024, 2024-07
    m_t = re.fullmatch(r"(?:THÁNG|THANG|T)?\s*0?([1-9]|1[0-2])\s*[/\-]\s*(\d{4})", s)
    if m_t:
        m, y = int(m_t.group(1)), int(m_t.group(2))
        return {
            "key": f"{m:02d}/{y}",
            "kind": "month",
            "year": y,
            "num": m,
            "start": datetime.date(y, m, 1),
            "end": _last_day_of_month(y, m),
            "sort_key": (y, m),
        }

    m_t2 = re.fullmatch(r"(\d{4})\s*[/\-]\s*0?([1-9]|1[0-2])", s)
    if m_t2:
        y, m = int(m_t2.group(1)), int(m_t2.group(2))
        return {
            "key": f"{m:02d}/{y}",
            "kind": "month",
            "year": y,
            "num": m,
            "start": datetime.date(y, m, 1),
            "end": _last_day_of_month(y, m),
            "sort_key": (y, m),
        }

    # Dạng Năm: 2024, Năm 2024
    m_y = re.fullmatch(r"(?:NĂM|NAM)?\s*(19\d{2}|20\d{2})", s)
    if m_y:
        y = int(m_y.group(1))
        return {
            "key": str(y),
            "kind": "year",
            "year": y,
            "num": 0,
            "start": datetime.date(y, 1, 1),
            "end": datetime.date(y, 12, 31),
            "sort_key": (y, 0),
        }

    return None


def period_key_to_date_range(period_key: str) -> Optional[Tuple[datetime.date, datetime.date]]:
    parsed = parse_period_token(period_key)
    if not parsed:
        return None
    return parsed["start"], parsed["end"]


def sort_period_keys(keys: Sequence[str]) -> List[str]:
    unique = list(dict.fromkeys(k for k in keys if k))

    def _key_fn(k: str):
        p = parse_period_token(k)
        if p:
            return (p["start"], p["end"], p["key"])
        return (datetime.date(9999, 12, 31), datetime.date(9999, 12, 31), str(k))

    return sorted(unique, key=_key_fn)


class PeriodFilter:
    """
    Cấu hình phạm vi kỳ đối chiếu thống nhất cho toàn bộ nguồn dữ liệu
    (HĐĐT Mua vào TCT, Bảng kê Mua vào Nội bộ, HĐĐT Bán ra TCT, Bảng kê Bán ra Nội bộ, Tờ khai 01/GTGT XML).
    """

    def __init__(
        self,
        mode: str = "all",
        ranges: Optional[List[Tuple[datetime.date, datetime.date]]] = None,
        period_keys: Optional[List[str]] = None,
        label: str = "Toàn bộ dữ liệu",
        use_declared_period_for_internal: bool = False,
    ):
        self.mode = mode  # all | month | quarter | year | date_range | period_list | match_xml
        self.ranges: List[Tuple[datetime.date, datetime.date]] = ranges or []
        self.period_keys: List[str] = period_keys or []
        self.label = label
        self.use_declared_period_for_internal = bool(use_declared_period_for_internal)

    @property
    def is_active(self) -> bool:
        return self.mode != "all" and (bool(self.ranges) or self.mode == "match_xml")

    @classmethod
    def all_periods(cls) -> "PeriodFilter":
        return cls(mode="all", ranges=[], period_keys=[], label="Toàn bộ dữ liệu (Không lọc kỳ)")

    @classmethod
    def for_month(
        cls, year: int, month: int, use_declared_period_for_internal: bool = False
    ) -> "PeriodFilter":
        start = datetime.date(year, month, 1)
        end = _last_day_of_month(year, month)
        pk = f"{month:02d}/{year}"
        return cls(
            mode="month",
            ranges=[(start, end)],
            period_keys=[pk],
            label=f"Tháng {pk} ({start:%d/%m/%Y} - {end:%d/%m/%Y})",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_month_range(
        cls,
        start_year: int,
        start_month: int,
        end_year: int,
        end_month: int,
        use_declared_period_for_internal: bool = False,
    ) -> "PeriodFilter":
        if not (1 <= start_month <= 12) or not (1 <= end_month <= 12):
            raise ValueError("Tháng phải nằm trong khoảng từ 01 đến 12.")
        if (start_year, start_month) > (end_year, end_month):
            raise ValueError(
                f"Kỳ bắt đầu ({start_month:02d}/{start_year}) không được lớn hơn kỳ kết thúc ({end_month:02d}/{end_year})."
            )
        if (start_year, start_month) == (end_year, end_month):
            return cls.for_month(start_year, start_month, use_declared_period_for_internal=use_declared_period_for_internal)

        start = datetime.date(start_year, start_month, 1)
        end = _last_day_of_month(end_year, end_month)
        keys: List[str] = []
        y, m = start_year, start_month
        while (y, m) <= (end_year, end_month):
            keys.append(f"{m:02d}/{y}")
            m += 1
            if m > 12:
                m = 1
                y += 1
        return cls(
            mode="month_range",
            ranges=[(start, end)],
            period_keys=keys,
            label=f"Từ Tháng {start_month:02d}/{start_year} đến Tháng {end_month:02d}/{end_year} ({start:%d/%m/%Y} - {end:%d/%m/%Y})",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_quarter(
        cls, year: int, quarter: int, use_declared_period_for_internal: bool = False
    ) -> "PeriodFilter":
        if quarter not in (1, 2, 3, 4):
            raise ValueError(f"Quý không hợp lệ: {quarter} (chỉ nhận 1..4)")
        sm = (quarter - 1) * 3 + 1
        em = sm + 2
        start = datetime.date(year, sm, 1)
        end = _last_day_of_month(year, em)
        pk = f"Q{quarter}/{year}"
        return cls(
            mode="quarter",
            ranges=[(start, end)],
            period_keys=[pk],
            label=f"Quý {quarter}/{year} ({start:%d/%m/%Y} - {end:%d/%m/%Y})",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_quarter_range(
        cls,
        start_year: int,
        start_quarter: int,
        end_year: int,
        end_quarter: int,
        use_declared_period_for_internal: bool = False,
    ) -> "PeriodFilter":
        if start_quarter not in (1, 2, 3, 4) or end_quarter not in (1, 2, 3, 4):
            raise ValueError("Quý phải nằm trong khoảng Q1 đến Q4.")
        if (start_year, start_quarter) > (end_year, end_quarter):
            raise ValueError(
                f"Kỳ bắt đầu (Q{start_quarter}/{start_year}) không được lớn hơn kỳ kết thúc (Q{end_quarter}/{end_year})."
            )
        if (start_year, start_quarter) == (end_year, end_quarter):
            return cls.for_quarter(start_year, start_quarter, use_declared_period_for_internal=use_declared_period_for_internal)

        sm = (start_quarter - 1) * 3 + 1
        em = (end_quarter - 1) * 3 + 3
        start = datetime.date(start_year, sm, 1)
        end = _last_day_of_month(end_year, em)
        keys: List[str] = []
        y, q = start_year, start_quarter
        while (y, q) <= (end_year, end_quarter):
            keys.append(f"Q{q}/{y}")
            q += 1
            if q > 4:
                q = 1
                y += 1
        return cls(
            mode="quarter_range",
            ranges=[(start, end)],
            period_keys=keys,
            label=f"Từ Quý {start_quarter}/{start_year} đến Quý {end_quarter}/{end_year} ({start:%d/%m/%Y} - {end:%d/%m/%Y})",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_year(
        cls, year: int, use_declared_period_for_internal: bool = False
    ) -> "PeriodFilter":
        start = datetime.date(year, 1, 1)
        end = datetime.date(year, 12, 31)
        return cls(
            mode="year",
            ranges=[(start, end)],
            period_keys=[str(year)],
            label=f"Năm {year} ({start:%d/%m/%Y} - {end:%d/%m/%Y})",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_year_range(
        cls,
        start_year: int,
        end_year: int,
        use_declared_period_for_internal: bool = False,
    ) -> "PeriodFilter":
        if start_year > end_year:
            raise ValueError(f"Năm bắt đầu ({start_year}) không được lớn hơn năm kết thúc ({end_year}).")
        if start_year == end_year:
            return cls.for_year(start_year, use_declared_period_for_internal=use_declared_period_for_internal)

        start = datetime.date(start_year, 1, 1)
        end = datetime.date(end_year, 12, 31)
        keys = [str(y) for y in range(start_year, end_year + 1)]
        return cls(
            mode="year_range",
            ranges=[(start, end)],
            period_keys=keys,
            label=f"Từ Năm {start_year} đến Năm {end_year} ({start:%d/%m/%Y} - {end:%d/%m/%Y})",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_date_range(
        cls,
        start_date: Any,
        end_date: Any,
        use_declared_period_for_internal: bool = False,
    ) -> "PeriodFilter":
        d1 = parse_date_input(start_date)
        d2 = parse_date_input(end_date)
        if not d1 or not d2:
            raise ValueError("Ngày bắt đầu / kết thúc không hợp lệ (dùng định dạng DD/MM/YYYY hoặc YYYY-MM-DD).")
        if d1 > d2:
            raise ValueError(f"Ngày bắt đầu ({d1:%d/%m/%Y}) không được lớn hơn ngày kết thúc ({d2:%d/%m/%Y}).")
        return cls(
            mode="date_range",
            ranges=[(d1, d2)],
            period_keys=[],
            label=f"Từ {d1:%d/%m/%Y} đến {d2:%d/%m/%Y}",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_period_list(
        cls,
        period_keys: Sequence[str],
        use_declared_period_for_internal: bool = False,
        label_prefix: str = "Các kỳ đã chọn",
    ) -> "PeriodFilter":
        parsed_items = []
        for tok in period_keys:
            p = parse_period_token(tok)
            if not p:
                raise ValueError(f"Không nhận diện được kỳ tính thuế: '{tok}'")
            parsed_items.append(p)
        if not parsed_items:
            return cls.all_periods()
        parsed_items.sort(key=lambda x: (x["start"], x["end"]))
        keys_norm = list(dict.fromkeys(p["key"] for p in parsed_items))
        ranges = [(p["start"], p["end"]) for p in parsed_items]
        label = (
            f"{label_prefix}: {', '.join(keys_norm)}"
            if len(keys_norm) <= 6
            else f"{label_prefix}: {keys_norm[0]} .. {keys_norm[-1]} ({len(keys_norm)} kỳ)"
        )
        return cls(
            mode="period_list",
            ranges=ranges,
            period_keys=keys_norm,
            label=label,
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def for_match_xml(cls, use_declared_period_for_internal: bool = False) -> "PeriodFilter":
        return cls(
            mode="match_xml",
            ranges=[],
            period_keys=[],
            label="Tự động khớp đúng các kỳ có trên Tờ khai XML 01/GTGT",
            use_declared_period_for_internal=use_declared_period_for_internal,
        )

    @classmethod
    def from_spec(
        cls,
        period_spec: Optional[str] = None,
        from_date: Optional[str] = None,
        to_date: Optional[str] = None,
        match_xml_periods: bool = False,
        use_declared_period_for_internal: bool = False,
    ) -> "PeriodFilter":
        """
        Parse cấu hình lọc kỳ từ CLI hoặc chuỗi nhập ngắn gọn:
        - '08/2024' hoặc 'T08/2024'
        - 'Q3/2024'
        - '2024'
        - 'Q1/2024,Q2/2024' hoặc '07/2024,08/2024'
        - '01/2024..06/2024' hoặc 'Q1/2024..Q2/2024' hoặc '01/07/2024..30/09/2024'
        - 'match-xml'
        """
        if match_xml_periods or (period_spec and period_spec.strip().lower() in ("match-xml", "match_xml", "xml")):
            return cls.for_match_xml(use_declared_period_for_internal=use_declared_period_for_internal)

        if from_date or to_date:
            if not (from_date and to_date):
                raise ValueError("Cần cung cấp đủ cả --from-date và --to-date.")
            return cls.for_date_range(
                from_date, to_date, use_declared_period_for_internal=use_declared_period_for_internal
            )

        if not period_spec or not period_spec.strip() or period_spec.strip().lower() in ("all", "tatca"):
            return cls.all_periods()

        spec = period_spec.strip()

        # Khoảng cách bằng '..' hoặc '->'
        m_rng = re.split(r"\s*(?:\.\.|->)\s*", spec, maxsplit=1)
        if len(m_rng) == 2 and m_rng[0] and m_rng[1]:
            left_s, right_s = m_rng[0].strip(), m_rng[1].strip()
            d1 = parse_date_input(left_s)
            d2 = parse_date_input(right_s)
            if d1 and d2:
                return cls.for_date_range(
                    d1, d2, use_declared_period_for_internal=use_declared_period_for_internal
                )
            p1 = parse_period_token(left_s)
            p2 = parse_period_token(right_s)
            if p1 and p2:
                if p1["start"] > p2["end"]:
                    raise ValueError(f"Kỳ bắt đầu ({p1['key']}) lớn hơn kỳ kết thúc ({p2['key']}).")
                if p1["kind"] == "month" and p2["kind"] == "month":
                    return cls.for_month_range(
                        p1["year"], p1["num"], p2["year"], p2["num"],
                        use_declared_period_for_internal=use_declared_period_for_internal,
                    )
                if p1["kind"] == "quarter" and p2["kind"] == "quarter":
                    return cls.for_quarter_range(
                        p1["year"], p1["num"], p2["year"], p2["num"],
                        use_declared_period_for_internal=use_declared_period_for_internal,
                    )
                if p1["kind"] == "year" and p2["kind"] == "year":
                    return cls.for_year_range(
                        p1["year"], p2["year"],
                        use_declared_period_for_internal=use_declared_period_for_internal,
                    )
                return cls(
                    mode="date_range",
                    ranges=[(p1["start"], p2["end"])],
                    period_keys=[p1["key"], p2["key"]],
                    label=f"Từ kỳ {p1['key']} đến {p2['key']} ({p1['start']:%d/%m/%Y} - {p2['end']:%d/%m/%Y})",
                    use_declared_period_for_internal=use_declared_period_for_internal,
                )
            raise ValueError(f"Không hiểu khoảng kỳ: '{spec}'")

        # Danh sách kỳ ngăn cách bởi ',' hoặc ';'
        parts = [p.strip() for p in re.split(r"[,;]+", spec) if p.strip()]
        if len(parts) > 1:
            return cls.for_period_list(
                parts, use_declared_period_for_internal=use_declared_period_for_internal
            )

        single = parse_period_token(parts[0])
        if not single:
            raise ValueError(
                f"Kỳ đối chiếu không hợp lệ: '{spec}'. Ví dụ đúng: '08/2024', 'Q3/2024', '2024', "
                f"'Q1/2024,Q2/2024', '01/2024..06/2024', '01/07/2024..30/09/2024'."
            )
        if single["kind"] == "month":
            return cls.for_month(
                single["year"], single["num"], use_declared_period_for_internal=use_declared_period_for_internal
            )
        if single["kind"] == "quarter":
            return cls.for_quarter(
                single["year"], single["num"], use_declared_period_for_internal=use_declared_period_for_internal
            )
        return cls.for_year(
            single["year"], use_declared_period_for_internal=use_declared_period_for_internal
        )

    def resolve_with_xml_periods(self, xml_periods_detail: Sequence[Dict[str, Any]]) -> "PeriodFilter":
        """Nếu mode == 'match_xml', chuyển sang PeriodFilter khớp đúng tập kỳ hiệu lực của XML."""
        if self.mode != "match_xml":
            return self
        keys = [
            p.get("period_key") or p.get("ky_tinh_thue", "")
            for p in xml_periods_detail
            if parse_period_token(p.get("period_key") or p.get("ky_tinh_thue", ""))
        ]
        if not keys:
            return PeriodFilter.all_periods()
        return PeriodFilter.for_period_list(
            keys,
            use_declared_period_for_internal=self.use_declared_period_for_internal,
            label_prefix="Khớp kỳ Tờ khai XML",
        )

    def contains_date(self, d: datetime.date) -> bool:
        if not self.is_active:
            return True
        return any(start <= d <= end for start, end in self.ranges)

    def contains_period_range(self, p_start: datetime.date, p_end: datetime.date) -> str:
        """
        Kiểm tra khoảng ngày [p_start, p_end] của 1 kỳ tờ khai XML so với phạm vi lọc:
        - 'contained': Nằm trọn trong (hoặc trùng khít với) một/nhiều khoảng lọc -> Giữ lại.
        - 'partial':   Có giao nhau nhưng tờ khai rộng hơn phạm vi lọc (VD lọc T07/2024 nhưng XML là Quý Q3/2024) -> Cảnh báo & loại để tránh so sánh lệch kỳ.
        - 'outside':   Nằm ngoài hoàn toàn -> Loại.
        """
        if not self.is_active:
            return "contained"

        # Kiểm tra xem mọi ngày của [p_start, p_end] có được phủ bởi union các khoảng self.ranges không
        merged = self._merged_ranges()
        for m_start, m_end in merged:
            if m_start <= p_start and p_end <= m_end:
                return "contained"

        # Nếu có giao nhau 1 phần -> partial
        for m_start, m_end in merged:
            if p_start <= m_end and m_start <= p_end:
                return "partial"
        return "outside"

    def _merged_ranges(self) -> List[Tuple[datetime.date, datetime.date]]:
        if not self.ranges:
            return []
        ordered = sorted(self.ranges, key=lambda x: (x[0], x[1]))
        merged = [ordered[0]]
        for s, e in ordered[1:]:
            prev_s, prev_e = merged[-1]
            # Nối 2 khoảng kề nhau (VD 31/03 và 01/04) thành 1 khoảng liên tục
            if s <= prev_e + datetime.timedelta(days=1):
                merged[-1] = (prev_s, max(prev_e, e))
            else:
                merged.append((s, e))
        return merged

    def preferred_granularity(self, xml_periods_detail: Optional[Sequence[Dict[str, Any]]] = None) -> str:
        """Xác định đơn vị chia kỳ tự nhiên ('quarter' hoặc 'month') cho bảng đối chiếu từng kỳ."""
        if xml_periods_detail:
            has_q = any(
                (parse_period_token(p.get("period_key") or p.get("ky_tinh_thue", "")) or {}).get("kind") == "quarter"
                for p in xml_periods_detail
            )
            if has_q:
                return "quarter"
            has_m = any(
                (parse_period_token(p.get("period_key") or p.get("ky_tinh_thue", "")) or {}).get("kind") == "month"
                for p in xml_periods_detail
            )
            if has_m:
                return "month"
        if self.mode in ("quarter", "quarter_range"):
            return "quarter"
        if any(str(k).upper().startswith("Q") for k in self.period_keys):
            return "quarter"
        return "month"


def _extract_invoice_date(inv: Dict[str, Any]) -> Optional[datetime.date]:
    d = inv.get("ngay_hd_date")
    if isinstance(d, datetime.datetime):
        return d.date()
    if isinstance(d, datetime.date):
        return d
    return parse_date_input(inv.get("ngay_hd"))


def _invoice_matches_filter(
    inv: Dict[str, Any], period_filter: PeriodFilter, is_internal: bool = False
) -> Tuple[bool, bool]:
    """
    Trả về (is_matched, is_undated).
    """
    if not period_filter.is_active:
        return True, False

    if is_internal and period_filter.use_declared_period_for_internal:
        if inv.get("ky_ke_khai_explicit", True) and period_filter.mode != "date_range":
            ky_raw = str(inv.get("ky_ke_khai", "") or "").strip()
            p_decl = parse_period_token(ky_raw)
            if p_decl:
                rel = period_filter.contains_period_range(p_decl["start"], p_decl["end"])
                return (rel == "contained"), False

    d = _extract_invoice_date(inv)
    if d is None:
        return False, True
    return period_filter.contains_date(d), False


def filter_invoices_by_period(
    invoices: List[Dict[str, Any]],
    period_filter: Optional[PeriodFilter],
    is_internal: bool = False,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """Lọc danh sách hóa đơn theo PeriodFilter, trả về (kept_list, stats)."""
    total = len(invoices)
    if not period_filter or not period_filter.is_active:
        return list(invoices), {
            "total": total,
            "kept": total,
            "excluded": 0,
            "undated": 0,
            "label": period_filter.label if period_filter else "Toàn bộ dữ liệu",
        }

    kept: List[Dict[str, Any]] = []
    undated = 0
    for inv in invoices:
        matched, is_undated = _invoice_matches_filter(inv, period_filter, is_internal=is_internal)
        if matched:
            kept.append(inv)
        elif is_undated:
            undated += 1

    return kept, {
        "total": total,
        "kept": len(kept),
        "excluded": total - len(kept),
        "undated": undated,
        "label": period_filter.label,
    }


def filter_xml_periods_by_period(
    periods_detail: Sequence[Dict[str, Any]],
    period_filter: Optional[PeriodFilter],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[str]]:
    """
    Lọc danh sách tờ khai 01/GTGT hiệu lực cuối cùng của từng kỳ theo PeriodFilter.
    Trả về (kept_periods, excluded_periods, warnings).
    """
    if not period_filter or not period_filter.is_active:
        return list(periods_detail), [], []

    kept: List[Dict[str, Any]] = []
    excluded: List[Dict[str, Any]] = []
    warnings: List[str] = []

    for p in periods_detail:
        pk = p.get("period_key") or p.get("ky_tinh_thue", "")
        parsed = parse_period_token(pk)
        if not parsed:
            excluded.append(p)
            warnings.append(f"Không xác định được khoảng ngày của tờ khai XML kỳ '{pk}' -> Đã loại khỏi phạm vi lọc.")
            continue
        rel = period_filter.contains_period_range(parsed["start"], parsed["end"])
        if rel == "contained":
            kept.append(p)
        elif rel == "partial":
            excluded.append(p)
            warnings.append(
                f"CẢNH BÁO LỆCH KỲ: Tờ khai XML kỳ '{pk}' ({parsed['start']:%d/%m/%Y}-{parsed['end']:%d/%m/%Y}) "
                f"rộng hơn phạm vi đang chọn ({period_filter.label}) -> Không gộp để tránh so sánh chéo kỳ gây lệch giả! "
                f"Hãy chọn đúng kỳ '{pk}'."
            )
        else:
            excluded.append(p)

    return kept, excluded, warnings


def detect_invoice_periods(
    invoices: Sequence[Dict[str, Any]],
    granularity: str = "month",
    use_declared_period: bool = False,
) -> List[str]:
    """Liệt kê các kỳ duy nhất (đã sắp xếp) xuất hiện trong danh sách hóa đơn."""
    keys = set()
    for inv in invoices:
        if use_declared_period:
            p_decl = parse_period_token(str(inv.get("ky_ke_khai", "") or ""))
            if p_decl:
                if granularity == "quarter":
                    keys.add(date_to_quarter_key(p_decl["start"]))
                elif granularity == "year":
                    keys.add(str(p_decl["year"]))
                else:
                    keys.add(date_to_month_key(p_decl["start"]))
                continue
        d = _extract_invoice_date(inv)
        if not d:
            continue
        if granularity == "quarter":
            keys.add(date_to_quarter_key(d))
        elif granularity == "year":
            keys.add(str(d.year))
        else:
            keys.add(date_to_month_key(d))
    return sort_period_keys(list(keys))


def analyze_period_coverage(
    in_gdt: Sequence[Dict[str, Any]] = (),
    in_nb: Sequence[Dict[str, Any]] = (),
    out_gdt: Sequence[Dict[str, Any]] = (),
    out_nb: Sequence[Dict[str, Any]] = (),
    xml_periods_detail: Sequence[Dict[str, Any]] = (),
    use_declared_period_for_internal: bool = False,
) -> Dict[str, Any]:
    """
    Quét độ phủ kỳ tính thuế trên tất cả các nguồn dữ liệu và phát hiện ngay các trường hợp lệch kỳ.
    """
    xml_keys = sort_period_keys(
        [p.get("period_key") or p.get("ky_tinh_thue", "") for p in xml_periods_detail if p]
    )
    has_xml_quarter = any((parse_period_token(k) or {}).get("kind") == "quarter" for k in xml_keys)
    granularity = "quarter" if has_xml_quarter else "month"

    by_source: Dict[str, List[str]] = {}
    if in_gdt:
        by_source["HĐĐT Mua vào (TCT)"] = detect_invoice_periods(in_gdt, granularity=granularity)
    if in_nb:
        by_source["Bảng kê Mua vào (Nội bộ)"] = detect_invoice_periods(
            in_nb, granularity=granularity, use_declared_period=use_declared_period_for_internal
        )
    if out_gdt:
        by_source["HĐĐT Bán ra (TCT)"] = detect_invoice_periods(out_gdt, granularity=granularity)
    if out_nb:
        by_source["Bảng kê Bán ra (Nội bộ)"] = detect_invoice_periods(
            out_nb, granularity=granularity, use_declared_period=use_declared_period_for_internal
        )
    if xml_keys:
        by_source["Tờ khai 01/GTGT (XML)"] = xml_keys

    # Tổng hợp toàn bộ tháng / quý / năm có mặt
    all_months = set()
    all_quarters = set()
    all_years = set()
    for inv_list, is_int in ((in_gdt, False), (in_nb, True), (out_gdt, False), (out_nb, True)):
        for m in detect_invoice_periods(inv_list, "month", use_declared_period=(is_int and use_declared_period_for_internal)):
            all_months.add(m)
        for q in detect_invoice_periods(inv_list, "quarter", use_declared_period=(is_int and use_declared_period_for_internal)):
            all_quarters.add(q)
        for y in detect_invoice_periods(inv_list, "year", use_declared_period=(is_int and use_declared_period_for_internal)):
            all_years.add(y)

    for xk in xml_keys:
        p = parse_period_token(xk)
        if not p:
            continue
        all_years.add(str(p["year"]))
        if p["kind"] == "quarter":
            all_quarters.add(p["key"])
            for m in range((p["num"] - 1) * 3 + 1, (p["num"] - 1) * 3 + 4):
                all_months.add(f"{m:02d}/{p['year']}")
        elif p["kind"] == "month":
            all_months.add(p["key"])
            all_quarters.add(date_to_quarter_key(p["start"]))

    # Kỳ giao nhau giữa các nguồn đang có dữ liệu
    non_empty_sets = [set(v) for v in by_source.values() if v]
    common_periods = sort_period_keys(list(set.intersection(*non_empty_sets))) if len(non_empty_sets) >= 2 else (
        sort_period_keys(list(non_empty_sets[0])) if non_empty_sets else []
    )

    # Cảnh báo lệch kỳ giữa từng cặp đối chiếu trực tiếp
    warnings: List[str] = []

    def _compare_pair(name_a: str, name_b: str):
        if name_a not in by_source or name_b not in by_source:
            return
        sa, sb = set(by_source[name_a]), set(by_source[name_b])
        if sa == sb:
            return
        only_a = sort_period_keys(list(sa - sb))
        only_b = sort_period_keys(list(sb - sa))
        parts = []
        if only_a:
            parts.append(f"{name_a} có thêm kỳ [{', '.join(only_a[:8])}{'...' if len(only_a) > 8 else ''}]")
        if only_b:
            parts.append(f"{name_b} có thêm kỳ [{', '.join(only_b[:8])}{'...' if len(only_b) > 8 else ''}]")
        warnings.append(
            f"CẢNH BÁO LỆCH KỲ ({name_a} vs {name_b}): {'; '.join(parts)}. "
            f"Nên chọn đúng kỳ chung để đối chiếu trọng tâm!"
        )

    _compare_pair("HĐĐT Mua vào (TCT)", "Bảng kê Mua vào (Nội bộ)")
    _compare_pair("HĐĐT Bán ra (TCT)", "Bảng kê Bán ra (Nội bộ)")

    in_src_name = "Bảng kê Mua vào (Nội bộ)" if "Bảng kê Mua vào (Nội bộ)" in by_source else "HĐĐT Mua vào (TCT)"
    out_src_name = "Bảng kê Bán ra (Nội bộ)" if "Bảng kê Bán ra (Nội bộ)" in by_source else "HĐĐT Bán ra (TCT)"
    if "Tờ khai 01/GTGT (XML)" in by_source:
        _compare_pair(in_src_name, "Tờ khai 01/GTGT (XML)")
        _compare_pair(out_src_name, "Tờ khai 01/GTGT (XML)")

    return {
        "granularity": granularity,
        "by_source": by_source,
        "all_months": sort_period_keys(list(all_months)),
        "all_quarters": sort_period_keys(list(all_quarters)),
        "all_years": sorted(all_years),
        "xml_periods": xml_keys,
        "common_periods": common_periods,
        "mismatch_warnings": warnings,
    }


def _invoice_bucket_key(
    inv: Dict[str, Any], granularity: str, use_declared_period: bool = False
) -> Optional[str]:
    if use_declared_period:
        p_decl = parse_period_token(str(inv.get("ky_ke_khai", "") or ""))
        if p_decl:
            return date_to_quarter_key(p_decl["start"]) if granularity == "quarter" else date_to_month_key(p_decl["start"])
    d = _extract_invoice_date(inv)
    if not d:
        return None
    return date_to_quarter_key(d) if granularity == "quarter" else date_to_month_key(d)


def build_per_period_reconciliation(
    in_gdt: Sequence[Dict[str, Any]] = (),
    in_nb: Sequence[Dict[str, Any]] = (),
    out_gdt: Sequence[Dict[str, Any]] = (),
    out_nb: Sequence[Dict[str, Any]] = (),
    vat_return: Optional[Dict[str, Any]] = None,
    period_filter: Optional[PeriodFilter] = None,
) -> Optional[Dict[str, Any]]:
    """
    Xây dựng bảng tổng hợp đối chiếu ĐÚNG KỲ cho từng kỳ tính thuế riêng biệt (Tháng hoặc Quý):
    Mỗi dòng chỉ so sánh hóa đơn của đúng kỳ đó với bảng kê và tờ khai 01/GTGT của chính kỳ đó.
    """
    xml_periods = (vat_return or {}).get("periods_detail") or []
    use_decl = bool(period_filter and period_filter.use_declared_period_for_internal)
    granularity = (
        period_filter.preferred_granularity(xml_periods)
        if period_filter
        else ("quarter" if any((parse_period_token(p.get("period_key") or "") or {}).get("kind") == "quarter" for p in xml_periods) else "month")
    )

    def _group(inv_list, is_int):
        buckets: Dict[str, List[Dict[str, Any]]] = {}
        for inv in inv_list:
            bk = _invoice_bucket_key(inv, granularity, use_declared_period=(is_int and use_decl))
            if not bk:
                bk = "Không rõ ngày"
            buckets.setdefault(bk, []).append(inv)
        return buckets

    g_in_gdt = _group(in_gdt, False)
    g_in_nb = _group(in_nb, True)
    g_out_gdt = _group(out_gdt, False)
    g_out_nb = _group(out_nb, True)

    xml_by_key: Dict[str, Dict[str, Any]] = {}
    for p in xml_periods:
        pk = p.get("period_key") or p.get("ky_tinh_thue", "")
        parsed = parse_period_token(pk)
        norm_k = parsed["key"] if parsed else pk
        if granularity == "quarter" and parsed and parsed["kind"] == "month":
            norm_k = date_to_quarter_key(parsed["start"])
        if norm_k not in xml_by_key:
            xml_by_key[norm_k] = {
                "ct23": 0.0, "ct24": 0.0, "ct25": 0.0, "ct34": 0.0, "ct35": 0.0, "count": 0
            }
        xml_by_key[norm_k]["ct23"] += float(p.get("ct23", 0.0) or 0.0)
        xml_by_key[norm_k]["ct24"] += float(p.get("ct24", 0.0) or 0.0)
        xml_by_key[norm_k]["ct25"] += float(p.get("ct25", 0.0) or 0.0)
        xml_by_key[norm_k]["ct34"] += float(p.get("ct34", 0.0) or 0.0)
        xml_by_key[norm_k]["ct35"] += float(p.get("ct35", 0.0) or 0.0)
        xml_by_key[norm_k]["count"] += 1

    all_keys = set(g_in_gdt.keys()) | set(g_in_nb.keys()) | set(g_out_gdt.keys()) | set(g_out_nb.keys()) | set(xml_by_key.keys())
    if not all_keys:
        return None

    sorted_keys = sort_period_keys([k for k in all_keys if k != "Không rõ ngày"])
    if "Không rõ ngày" in all_keys:
        sorted_keys.append("Không rõ ngày")

    has_in_gdt = bool(in_gdt)
    has_in_nb = bool(in_nb)
    has_out_gdt = bool(out_gdt)
    has_out_nb = bool(out_nb)
    has_xml = bool(xml_by_key)

    rows: List[Dict[str, Any]] = []
    for pk in sorted_keys:
        ig = g_in_gdt.get(pk, [])
        inb = g_in_nb.get(pk, [])
        og = g_out_gdt.get(pk, [])
        onb = g_out_nb.get(pk, [])
        xp = xml_by_key.get(pk)

        ig_ds = sum(float(x.get("doanh_so", 0) or 0) for x in ig)
        ig_th = sum(float(x.get("tien_thue", 0) or 0) for x in ig)
        inb_ds = sum(float(x.get("doanh_so", 0) or 0) for x in inb)
        inb_th = sum(float(x.get("tien_thue", 0) or 0) for x in inb)

        og_ds = sum(float(x.get("doanh_so", 0) or 0) for x in og)
        og_th = sum(float(x.get("tien_thue", 0) or 0) for x in og)
        onb_ds = sum(float(x.get("doanh_so", 0) or 0) for x in onb)
        onb_th = sum(float(x.get("tien_thue", 0) or 0) for x in onb)

        # Nguồn hóa đơn đại diện đối chiếu tờ khai (ưu tiên Nội bộ nếu có, giống logic chính)
        fin_in_ds = inb_ds if has_in_nb else ig_ds
        fin_in_th = inb_th if has_in_nb else ig_th
        fin_out_ds = onb_ds if has_out_nb else og_ds
        fin_out_th = onb_th if has_out_nb else og_th

        tk23 = xp["ct23"] if xp else 0.0
        tk24 = xp["ct24"] if xp else 0.0
        tk25 = xp["ct25"] if xp else 0.0
        tk34 = xp["ct34"] if xp else 0.0
        tk35 = xp["ct35"] if xp else 0.0

        diff_in_gdt_nb = (ig_th - inb_th) if (has_in_gdt and has_in_nb) else 0.0
        diff_out_gdt_nb = (og_th - onb_th) if (has_out_gdt and has_out_nb) else 0.0
        diff_in_tk = (fin_in_th - tk24) if has_xml else 0.0
        diff_out_tk = (fin_out_th - tk35) if has_xml else 0.0

        issues = []
        if has_in_gdt and has_in_nb and abs(diff_in_gdt_nb) > 1000:
            issues.append("Lệch thuế Mua vào (TCT vs NB)")
        if has_out_gdt and has_out_nb and abs(diff_out_gdt_nb) > 1000:
            issues.append("Lệch thuế Bán ra (TCT vs NB)")
        if has_xml and not xp:
            issues.append("Thiếu Tờ khai XML kỳ này")
        else:
            if has_xml and (has_in_gdt or has_in_nb) and abs(diff_in_tk) > 1000:
                issues.append("Lệch [24] Mua vào vs Tờ khai")
            if has_xml and (has_out_gdt or has_out_nb) and abs(diff_out_tk) > 1000:
                issues.append("Lệch [35] Bán ra vs Tờ khai")

        status = "; ".join(issues) if issues else "Khớp đúng kỳ"

        rows.append({
            "period_key": pk,
            "in_gdt_count": len(ig),
            "in_gdt_ds": ig_ds,
            "in_gdt_thue": ig_th,
            "in_nb_count": len(inb),
            "in_nb_ds": inb_ds,
            "in_nb_thue": inb_th,
            "diff_in_gdt_nb_thue": diff_in_gdt_nb,
            "tk_ct23": tk23,
            "tk_ct24": tk24,
            "tk_ct25": tk25,
            "diff_in_tk_thue": diff_in_tk,
            "out_gdt_count": len(og),
            "out_gdt_ds": og_ds,
            "out_gdt_thue": og_th,
            "out_nb_count": len(onb),
            "out_nb_ds": onb_ds,
            "out_nb_thue": onb_th,
            "diff_out_gdt_nb_thue": diff_out_gdt_nb,
            "tk_ct34": tk34,
            "tk_ct35": tk35,
            "diff_out_tk_thue": diff_out_tk,
            "has_xml_period": bool(xp),
            "status": status,
        })

    return {
        "granularity": granularity,
        "filter_label": period_filter.label if period_filter else "Toàn bộ dữ liệu",
        "rows": rows,
        "has_xml": has_xml,
        "mismatch_period_count": sum(1 for r in rows if r["status"] != "Khớp đúng kỳ"),
    }
