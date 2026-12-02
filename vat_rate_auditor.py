# -*- coding: utf-8 -*-
"""
Sổ tay Kiểm tra Thuế suất GTGT (2020 - 2026) tích hợp cho VAT Reconciliation Pro.
Phân tích, đối chiếu thuế suất GTGT từng hóa đơn theo 8 kỳ chính sách,
kiểm tra nhóm 5%/KCT/KKT, danh mục loại trừ Phụ lục I/II/III, kiểm tra sai số học,
tính chênh lệch và trích dẫn đầy đủ căn cứ pháp lý.
"""

import datetime
import re
from collections import defaultdict
from typing import Any, Callable, Dict, List, Optional, Tuple

from excel_normalizer import ExcelNormalizer, parse_date, parse_number, parse_tax_rate


def get_vat_policy_period(dt_obj: Optional[datetime.date]) -> Tuple[str, bool, str, Optional[str]]:
    """
    Xác định kỳ chính sách giảm thuế GTGT theo ngày hóa đơn.
    Trả về: (nhãn_kỳ, có_giảm_8_phần_trăm, căn_cứ_nghị_định, mã_nghị_định)
    """
    if dt_obj is None:
        return (
            "Thiếu / Không rõ ngày HĐ",
            False,
            "Không xác định được ngày hóa đơn để đối chiếu hiệu lực các Nghị định giảm thuế GTGT.",
            None,
        )

    if dt_obj < datetime.date(2022, 2, 1):
        return (
            "Trước 01/02/2022 (Chưa giảm)",
            False,
            "Chưa áp dụng chính sách giảm thuế GTGT 8% (NQ 43/2022/QH15 và NĐ 15/2022/NĐ-CP có hiệu lực từ ngày 01/02/2022).",
            None,
        )
    if dt_obj <= datetime.date(2022, 12, 31):
        return (
            "01/02/2022 - 31/12/2022 (NĐ 15/2022)",
            True,
            "Khoản 1 Điều 1 NĐ 15/2022/NĐ-CP (hiệu lực 01/02/2022 - 31/12/2022) hướng dẫn NQ 43/2022/QH15",
            "ND15",
        )
    if dt_obj <= datetime.date(2023, 6, 30):
        return (
            "01/01/2023 - 30/06/2023 (Hết NĐ 15)",
            False,
            "Khoảng chuyển tiếp chưa áp dụng giảm thuế 8% (NĐ 15/2022 hết hiệu lực 31/12/2022; NĐ 44/2023 có hiệu lực từ 01/07/2023).",
            None,
        )
    if dt_obj <= datetime.date(2023, 12, 31):
        return (
            "01/07/2023 - 31/12/2023 (NĐ 44/2023)",
            True,
            "Khoản 1 Điều 1 NĐ 44/2023/NĐ-CP (hiệu lực 01/07/2023 - 31/12/2023) hướng dẫn NQ 101/2023/QH15",
            "ND44",
        )
    if dt_obj <= datetime.date(2024, 6, 30):
        return (
            "01/01/2024 - 30/06/2024 (NĐ 94/2023)",
            True,
            "Khoản 1 Điều 1 NĐ 94/2023/NĐ-CP (hiệu lực 01/01/2024 - 30/06/2024) hướng dẫn NQ 110/2023/QH15",
            "ND94",
        )
    if dt_obj <= datetime.date(2024, 12, 31):
        return (
            "01/07/2024 - 31/12/2024 (NĐ 72/2024)",
            True,
            "Khoản 1 Điều 1 NĐ 72/2024/NĐ-CP (hiệu lực 01/07/2024 - 31/12/2024) hướng dẫn NQ 142/2024/QH15",
            "ND72",
        )
    if dt_obj <= datetime.date(2025, 6, 30):
        return (
            "01/01/2025 - 30/06/2025 (NĐ 180/2024)",
            True,
            "Khoản 1 Điều 1 NĐ 180/2024/NĐ-CP (hiệu lực 01/01/2025 - 30/06/2025) hướng dẫn NQ 174/2024/QH15",
            "ND180",
        )
    if dt_obj <= datetime.date(2026, 12, 31):
        return (
            "01/07/2025 - 31/12/2026 (NĐ 174/2025)",
            True,
            "Khoản 1 Điều 1 NĐ 174/2025/NĐ-CP (hiệu lực 01/07/2025 - 31/12/2026) hướng dẫn NQ 204/2025/QH15 & Luật Thuế GTGT 48/2024/QH15",
            "ND174",
        )
    return (
        "Từ 01/01/2027 (Sau NĐ 174/2025)",
        False,
        "NĐ 174/2025/NĐ-CP hết hiệu lực ngày 31/12/2026; áp dụng Luật Thuế GTGT 48/2024/QH15 (10% trừ trường hợp có quy định gia hạn mới).",
        None,
    )


def _format_orig_rate_label(ts_float: float, ts_text: str) -> str:
    txt = (ts_text or "").strip().upper()
    if txt in ("KCT", "KKT"):
        return txt
    if ts_float > 0:
        pct = round(ts_float * 100, 2)
        if abs(pct - round(pct)) < 1e-6:
            return f"{int(round(pct))}%"
        return f"{pct}%"
    if txt:
        return txt
    return "0%"


def _compare_rate_and_amount(
    expected_rate_float: Optional[float],
    expected_rate_label: str,
    orig_rate_float: float,
    orig_rate_label: str,
    doanh_so: float,
    tien_thue_goc: float,
    custom_note: str = "",
) -> Tuple[str, float]:
    """
    So sánh thuế suất đúng quy định với thuế suất gốc & kiểm tra số học tiền thuế.
    Trả về: (Kết quả đối chiếu, Chênh lệch tiền thuế = Gốc - Đúng)
    """
    if expected_rate_float is None:
        return (custom_note or "Cần kiểm tra lại HĐ", 0.0)

    expected_tax = round(doanh_so * expected_rate_float)
    diff = round(tien_thue_goc - expected_tax)

    # Kiểm tra khớp thuế suất (theo tỷ lệ % hoặc KCT/KKT)
    if expected_rate_label in ("KCT", "KKT"):
        if orig_rate_label == expected_rate_label and abs(tien_thue_goc) <= 1000:
            return (f"Đúng ({expected_rate_label})", 0.0)
        return (f"Sai - Đáng lẽ {expected_rate_label}", diff)

    rate_match = abs(orig_rate_float - expected_rate_float) < 1e-4
    if rate_match:
        if abs(diff) <= 1000:
            if custom_note:
                return (custom_note, 0.0)
            return (f"Đúng ({expected_rate_label})", 0.0)
        return (f"Sai số học tiền thuế ({expected_rate_label})", diff)

    if custom_note:
        return (custom_note, diff)
    return (f"Sai - Đáng lẽ {expected_rate_label}", diff)


def classify_invoice_vat_rate(record: Dict[str, Any]) -> Dict[str, Any]:
    """
    Phân tích và đánh giá thuế suất GTGT cho 1 bản ghi hóa đơn đã chuẩn hóa.
    Thứ tự ưu tiên:
      1. Nhóm 5% / KCT / KKT (theo TT 219/2013 & Luật 48/2024)
      2. Nhóm loại trừ 10% theo Phụ lục I, II, III của Nghị định giảm thuế
      3. Nhóm được giảm 8% trong kỳ giảm thuế (hoặc 10% ngoài kỳ)
      4. Nhóm mô tả chung chung / gộp nhiều thuế suất -> Cần kiểm tra lại HĐ
    """
    dt_obj = record.get("ngay_hd_date")
    if dt_obj is None and record.get("ngay_hd"):
        dt_obj, _ = parse_date(record.get("ngay_hd"))

    e_raw = str(record.get("dien_giai", "") or "")
    e = e_raw.lower()
    doanh_so = float(record.get("doanh_so") or 0.0)
    tien_thue = float(record.get("tien_thue") or 0.0)
    ts_float = float(record.get("thue_suat_float") or 0.0)
    ts_text = str(record.get("thue_suat_text") or "")
    if not ts_text and ts_float == 0.0 and record.get("thue_suat") is not None:
        ts_float, ts_text = parse_tax_rate(record.get("thue_suat"))

    orig_rate_label = _format_orig_rate_label(ts_float, ts_text)
    period_label, in_red, decree_ref, decree_code = get_vat_policy_period(dt_obj)

    def build_result(
        group_name: str,
        expected_rate_label: str,
        expected_rate_float: Optional[float],
        legal_basis: str,
        custom_status: str = "",
    ) -> Dict[str, Any]:
        status, diff = _compare_rate_and_amount(
            expected_rate_float=expected_rate_float,
            expected_rate_label=expected_rate_label,
            orig_rate_float=ts_float,
            orig_rate_label=orig_rate_label,
            doanh_so=doanh_so,
            tien_thue_goc=tien_thue,
            custom_note=custom_status,
        )
        expected_tax = round(doanh_so * expected_rate_float) if expected_rate_float is not None else None
        return {
            "ky_chinh_sach": period_label,
            "nhom_nganh_hang": group_name,
            "thue_suat_goc_label": orig_rate_label,
            "thue_suat_dung": expected_rate_label,
            "tien_thue_dung": expected_tax,
            "ket_qua_kiem_tra": status,
            "chenh_lech_thue": diff,
            "can_cu_phap_ly": legal_basis,
        }

    # --- BƯỚC 0: THIẾU NGÀY HÓA ĐƠN ---
    if dt_obj is None:
        return build_result(
            "Không xác định ngày HĐ",
            "Cần kiểm tra lại HĐ",
            None,
            decree_ref,
            custom_status="Cần kiểm tra lại HĐ (Thiếu ngày)",
        )

    # --- BƯỚC 1: NHÓM 5% / KCT / KKT (ƯU TIÊN KIỂM TRA TRƯỚC) ---
    # 1.1 Nước sạch phục vụ SX, sinh hoạt
    if re.search(r"\b(tiền nước|nước sạch|cấp nước)\b", e):
        return build_result(
            "Nước sạch phục vụ SX, sinh hoạt (5%)",
            "5%",
            0.05,
            "Khoản 2 Điều 10 Thông tư 219/2013/TT-BTC (và Khoản 2 Điều 9 Luật Thuế GTGT 48/2024/QH15 từ 01/07/2025): "
            "Nước sạch phục vụ sản xuất và sinh hoạt áp dụng thuế suất 5%. Không thuộc diện giảm 8% (chỉ giảm đối với hàng hóa, dịch vụ đang chịu thuế suất 10%).",
        )

    # 1.2 Thuốc, vật tư y tế, bộ kít xét nghiệm
    if re.search(r"(kít xét nghiệm|kit xét nghiệm|bộ xét nghiệm|thuốc chữa bệnh|thuốc phòng bệnh|dược phẩm|vật tư y tế|trang thiết bị y tế)", e):
        return build_result(
            "Thiết bị, vật tư y tế / Thuốc chữa bệnh (5%)",
            "5%",
            0.05,
            "Khoản 11 Điều 10 Thông tư 219/2013/TT-BTC; Khoản 8 Điều 1 Thông tư 26/2015/TT-BTC; Thông tư 43/2021/TT-BTC: "
            "Thuốc phòng bệnh, chữa bệnh và trang thiết bị, dụng cụ y tế áp dụng thuế suất 5% (không thuộc diện giảm 8%). "
            "Lưu ý: Từ 01/07/2025 theo Luật Thuế GTGT 48/2024/QH15 cần kiểm tra danh mục thuốc/thiết bị y tế thuộc 5%.",
        )

    # 1.3 Nông sản, trái cây tươi sống chưa chế biến
    if re.search(r"(trái cây tươi|hoa quả tươi|nông sản chưa chế biến|rau củ tươi|thịt tươi sống|thủy sản tươi)", e):
        return build_result(
            "Nông sản, thực phẩm tươi sống chưa chế biến",
            "Cần kiểm tra (KKT / 5%)",
            None,
            "Khoản 1 Điều 4 & Khoản 5 Điều 5 Thông tư 219/2013/TT-BTC (và Luật 48/2024/QH15 từ 01/07/2025): "
            "Sản phẩm trồng trọt, chăn nuôi, thủy sản chưa chế biến thành sản phẩm khác hoặc chỉ qua sơ chế thông thường: "
            "Ở khâu tự sản xuất/nhập khẩu thuộc diện KCT; DN nộp thuế khấu trừ bán cho DN/HTX ở khâu kinh doanh thương mại thuộc diện Không kê khai, tính nộp thuế (KKT); bán cho hộ/cá nhân trực tiếp chịu 5%.",
            custom_status="Cần kiểm tra lại HĐ",
        )

    # 1.4 Đào tạo, dạy học, dạy nghề (KCT)
    if re.search(r"(học phí|đào tạo nghề|dạy học|khóa học chuyên môn|đào tạo nhân sự)", e):
        return build_result(
            "Giáo dục, đào tạo (KCT)",
            "KCT",
            0.0,
            "Khoản 13 Điều 4 Thông tư 219/2013/TT-BTC (và Khoản 13 Điều 5 Luật Thuế GTGT 48/2024/QH15): "
            "Dạy học, dạy nghề theo quy định của pháp luật thuộc đối tượng Không chịu thuế GTGT (KCT). "
            "Lưu ý: Nếu là dịch vụ hội thảo/tư vấn/đào tạo kỹ năng mềm không thuộc hệ thống giáo dục quốc dân thì chịu thuế 10% (hoặc 8% nếu trong kỳ giảm thuế).",
        )

    # --- BƯỚC 2: NHÓM LOẠI TRỪ KHÔNG GIẢM THUẾ (GIỮ 10% THEO PHỤ LỤC I, II, III) ---
    # 2.1 Viễn thông, cước điện thoại, internet
    if re.search(r"(viễn thông|cước điện thoại|cước di động|cước internet|cước cáp quang|truyền số liệu|tin nhắn sms|brandname)", e):
        return build_result(
            "Dịch vụ viễn thông (Phụ lục I - Loại trừ 10%)",
            "10%",
            0.10,
            "Điều 10 Thông tư 219/2013/TT-BTC (thuế suất chuẩn 10%). Nếu phát sinh trong kỳ giảm thuế: "
            f"Bị loại trừ không giảm 8% theo {decree_ref} — Phụ lục I (Dịch vụ viễn thông, mã ngành cấp 2/5 theo QĐ 43/2018/QĐ-TTg).",
        )

    # 2.2 Công nghệ thông tin, phần mềm dịch vụ/SaaS, tên miền, hosting
    if re.search(r"(công nghệ thông tin|phần mềm|software|saas|cloud|hosting|tên miền|domain|server|máy chủ|email doanh nghiệp|chữ ký số|hóa đơn điện tử|bản quyền phần mềm)", e):
        if re.search(r"(sản xuất phần mềm|bàn giao mã nguồn|thiết kế phần mềm theo yêu cầu)", e):
            return build_result(
                "Sản phẩm/dịch vụ phần mềm (Cần tách KCT vs 10%)",
                "Cần kiểm tra (KCT / 10%)",
                None,
                "Khoản 21 Điều 4 Thông tư 219/2013/TT-BTC: Phần mềm máy tính và dịch vụ phần mềm thuộc đối tượng Không chịu thuế GTGT (KCT). "
                "Trường hợp là dịch vụ CNTT, SaaS, bảo trì/hỗ trợ vận hành chịu thuế 10% (không được giảm 8% do thuộc Phụ lục I các Nghị định giảm thuế).",
                custom_status="Cần kiểm tra lại HĐ",
            )
        return build_result(
            "CNTT / Dịch vụ số / Chữ ký số / Hosting (Phụ lục I - Loại trừ 10%)",
            "10%",
            0.10,
            "Khoản 1 Điều 1 các Nghị định giảm thuế GTGT — Phụ lục I (Hoạt động công nghệ thông tin theo pháp luật về CNTT thuộc nhóm loại trừ, không được giảm 8%). "
            "Lưu ý: Nếu hóa đơn là sản phẩm phần mềm thuần túy theo NĐ 71/2007/NĐ-CP và Khoản 21 Điều 4 TT 219/2013/TT-BTC thì thuộc đối tượng KCT.",
        )

    # 2.3 Tài chính, ngân hàng, bảo hiểm
    if re.search(r"(phí ngân hàng|chuyển tiền|bảo lãnh|tài chính|bảo hiểm|chứng khoán|lãi vay|thẩm định tín dụng)", e):
        return build_result(
            "Tài chính, ngân hàng, bảo hiểm (Phụ lục I - 10% hoặc KCT)",
            "10%",
            0.10,
            f"Thuộc nhóm Hoạt động tài chính, ngân hàng, bảo hiểm — Phụ lục I ({decree_ref if in_red else 'Điều 11 TT 219/2013/TT-BTC'}): "
            "Không được giảm thuế 8%. (Lưu ý: Dịch vụ cấp tín dụng, chuyển khoản nội bộ, bảo hiểm nhân thọ thuộc KCT theo Điều 4 TT 219/2013; phí dịch vụ ngân hàng chịu 10%).",
        )

    # 2.4 Kinh doanh bất động sản, cho thuê nhà/văn phòng/mặt bằng
    if re.search(r"(bất động sản|thuê văn phòng|thuê mặt bằng|tiền thuê nhà|thuê kho bãi|thuê đất)", e):
        return build_result(
            "Kinh doanh BĐS / Cho thuê mặt bằng (Phụ lục I - Loại trừ 10%)",
            "10%",
            0.10,
            f"Kinh doanh bất động sản (bao gồm cho thuê nhà, văn phòng, mặt bằng) thuộc Phụ lục I danh mục loại trừ không giảm thuế GTGT theo {decree_ref if in_red else 'Điều 11 TT 219/2013/TT-BTC'}.",
        )

    # 2.5 Hàng hóa, dịch vụ chịu thuế TTĐB (bia, rượu, thuốc lá, ô tô <24 chỗ, karaoke, massage...)
    if re.search(r"(karaoke|massage|vũ trường|casino|bia |rượu |thuốc lá|xì gà|ô tô dưới 24 chỗ|xe con)", e):
        return build_result(
            "Hàng hóa/dịch vụ chịu Thuế TTĐB (Phụ lục II - Loại trừ 10%)",
            "10%",
            0.10,
            f"Hàng hóa, dịch vụ chịu thuế tiêu thụ đặc biệt thuộc Phụ lục II danh mục loại trừ không được giảm thuế 8% ({decree_ref if in_red else 'Điều 11 TT 219/2013/TT-BTC'}).",
        )

    # 2.6 Kim loại & sản phẩm kim loại đúc sẵn, khai khoáng, hóa chất
    if re.search(r"(sắt thép|thép hình|thép tấm|nhôm đúc|đồng tấm|kim loại đúc sẵn|hóa chất cơ bản|xăng dầu|than cốc)", e):
        return build_result(
            "Kim loại / Khai khoáng / Hóa chất (Phụ lục I - Loại trừ 10%)",
            "10%",
            0.10,
            f"Sản phẩm khai khoáng, kim loại và sản phẩm từ kim loại đúc sẵn, dầu mỏ tinh chế, hóa chất thuộc Phụ lục I không được giảm 8% ({decree_ref if in_red else 'Điều 11 TT 219/2013/TT-BTC'}).",
        )

    # --- BƯỚC 3: XỬ LÝ NGOÀI KỲ GIẢM THUẾ ---
    if not in_red:
        return build_result(
            "Hàng hóa / Dịch vụ chịu thuế 10% (Ngoài kỳ giảm thuế)",
            "10%",
            0.10,
            f"{decree_ref} Áp dụng thuế suất 10% theo Điều 11 Thông tư 219/2013/TT-BTC (hoặc Điều 9 Luật Thuế GTGT 48/2024/QH15 từ 01/07/2025).",
        )

    # --- BƯỚC 4: TRONG KỲ GIẢM THUẾ (XÉT NHÓM ĐƯỢC GIẢM 8% & NHÓM CẦN KIỂM TRA) ---
    # 4.1 Khách sạn / Lưu trú (lưu ý tách massage/karaoke nếu có)
    if re.search(r"(khách sạn|hotel|lưu trú|phòng nghỉ|resort|homestay)", e):
        if "massage" in e or "karaoke" in e or "spa" in e:
            return build_result(
                "Dịch vụ lưu trú kèm massage/spa/karaoke",
                "8% (Kiểm tra tách dòng HĐ)",
                0.08,
                f"{decree_ref}: Dịch vụ lưu trú, phòng nghỉ được giảm xuống 8%. Riêng dịch vụ massage, karaoke thuộc Phụ lục II (chịu TTĐB) phải áp dụng 10%. Cần kiểm tra tách dòng trên HĐ gốc.",
                custom_status="Sai - Đáng lẽ 8% (trừ massage/karaoke)" if abs(ts_float - 0.10) < 1e-4 else "",
            )
        return build_result(
            "Dịch vụ lưu trú / Khách sạn (8%)",
            "8%",
            0.08,
            f"{decree_ref}: Dịch vụ lưu trú, phòng nghỉ khách sạn đang áp dụng mức thuế suất 10%, không thuộc Phụ lục I, II, III nên được giảm xuống 8%.",
        )

    # 4.2 Vận chuyển, logistics, chuyển phát nhanh
    if re.search(r"(vận chuyển|vận tải|giao nhận|chuyển phát|cước xe|taxi|grab|thuê xe|vé máy bay|vé tàu|logistics|bốc xếp)", e):
        return build_result(
            "Dịch vụ vận tải, chuyển phát, thuê xe (8%)",
            "8%",
            0.08,
            f"{decree_ref}: Dịch vụ vận tải hàng hóa/hành khách, chuyển phát nhanh, thuê phương tiện vận tải không thuộc danh mục loại trừ Phụ lục I, II, III nên được giảm thuế GTGT từ 10% xuống 8%.",
        )

    # 4.3 Ăn uống, nhà hàng, tiếp khách, suất ăn
    if re.search(r"(ăn uống|tiếp khách|nhà hàng|suất ăn|cơm trưa|tiệc|cà phê|nước giải khát|trà sữa|bánh kẹo)", e):
        return build_result(
            "Dịch vụ ăn uống, nhà hàng (8%)",
            "8%",
            0.08,
            f"{decree_ref}: Dịch vụ ăn uống, phục vụ đồ ăn uống thông thường (trừ rượu/bia chịu TTĐB thuộc Phụ lục II) được giảm thuế GTGT từ 10% xuống 8%.",
        )

    # 4.4 Văn phòng phẩm, in ấn, bao bì, ấn phẩm
    if re.search(r"(văn phòng phẩm|giấy in|giấy a4|bút |mực in|in ấn|bao bì|hộp giấy|túi giấy|túi nilon|băng keo|bìa còng)", e):
        return build_result(
            "Văn phòng phẩm, in ấn, bao bì (8%)",
            "8%",
            0.08,
            f"{decree_ref}: Văn phòng phẩm, dịch vụ in ấn, bao bì giấy/nhựa không thuộc Phụ lục I, II, III nên được giảm thuế GTGT từ 10% xuống 8%.",
        )

    # 4.5 Dịch vụ marketing, quảng cáo, truyền thông, sản xuất nội dung, sự kiện, tư vấn
    if re.search(r"(marketing|quảng cáo|truyền thông|sự kiện|event|chụp ảnh|quay phim|sản xuất video|thiết kế đồ họa|tư vấn|kiểm toán|kế toán|dịch thuật|cộng tác viên)", e):
        return build_result(
            "Dịch vụ chuyên môn, quảng cáo, sự kiện (8%)",
            "8%",
            0.08,
            f"{decree_ref}: Dịch vụ quảng cáo, marketing, tổ chức sự kiện, tư vấn quản lý/kế toán, dịch thuật không thuộc danh mục loại trừ Phụ lục I, II, III nên được giảm thuế GTGT xuống 8%.",
        )

    # 4.6 Thiết bị, máy móc, vật tư, sửa chữa, vệ sinh
    if re.search(r"(sửa chữa|bảo dưỡng|vệ sinh|bảo vệ|dụng cụ|vật tư|trang phục|đồng phục|nội thất|bàn ghế|điện gia dụng|máy lạnh|đèn chiếu sáng)", e):
        return build_result(
            "Thiết bị thông thường / Sửa chữa / Dịch vụ khác (8%)",
            "8%",
            0.08,
            f"{decree_ref}: Hàng hóa tiêu dùng, trang thiết bị thông thường và dịch vụ sửa chữa, bảo dưỡng, vệ sinh không thuộc Phụ lục I, II, III nên được giảm xuống 8%.",
        )

    # 4.7 Mô tả chung chung hoặc nhạy cảm cần kiểm tra hóa đơn gốc
    if re.search(r"(^hàng hóa$|hàng hóa chung|chi phí khác|phí dịch vụ chung|siêu thị|bách hóa|tổng hợp)", e) or len(e.strip()) < 5:
        return build_result(
            "Diễn giải chung chung / Hóa đơn tổng hợp nhiều mặt hàng",
            "Cần kiểm tra (8% / 10% / 5%)",
            None,
            f"{decree_ref}: Diễn giải hóa đơn quá ngắn hoặc tổng hợp nhiều mặt hàng (ví dụ siêu thị có thể lẫn thực phẩm 5%/8%, đồ uống có cồn 10%). Cần đối chiếu chi tiết từng dòng trên hóa đơn gốc.",
            custom_status="Cần kiểm tra lại HĐ",
        )

    # 4.8 Mặc định trong kỳ giảm thuế cho các hàng hóa/dịch vụ thông thường không có từ khóa loại trừ
    return build_result(
        "Hàng hóa, dịch vụ thông thường (Dự kiến 8% - Kiểm tra chi tiết)",
        "8%",
        0.08,
        f"{decree_ref}: Chưa thấy từ khóa thuộc Phụ lục I, II, III loại trừ; dự kiến áp dụng mức giảm 8% (khuyến nghị đối chiếu mã HS/QĐ 43/2018 trên hóa đơn gốc nếu là thiết bị điện tử/kim loại).",
    )


def audit_invoice_records(records: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Chạy Sổ tay Kiểm tra Thuế suất trên danh sách hóa đơn đã chuẩn hóa.
    Trả về dict gồm danh sách kết quả chi tiết + bảng tổng hợp theo trạng thái & kỳ chính sách.
    """
    audited_rows: List[Dict[str, Any]] = []
    by_status = defaultdict(lambda: {"count": 0, "doanh_so": 0.0, "tien_thue_goc": 0.0, "chenh_lech": 0.0})
    by_period = defaultdict(lambda: {"count": 0, "doanh_so": 0.0, "tien_thue_goc": 0.0, "chenh_lech": 0.0})
    totals = {"count": 0, "doanh_so": 0.0, "tien_thue_goc": 0.0, "chenh_lech": 0.0, "error_count": 0, "check_count": 0}

    for rec in records:
        audit_info = classify_invoice_vat_rate(rec)
        merged = dict(rec)
        merged.update(audit_info)
        audited_rows.append(merged)

        st = audit_info["ket_qua_kiem_tra"]
        per = audit_info["ky_chinh_sach"]
        ds = float(rec.get("doanh_so") or 0.0)
        tt = float(rec.get("tien_thue") or 0.0)
        cl = float(audit_info["chenh_lech_thue"] or 0.0)

        for bucket in (by_status[st], by_period[per]):
            bucket["count"] += 1
            bucket["doanh_so"] += ds
            bucket["tien_thue_goc"] += tt
            bucket["chenh_lech"] += cl

        totals["count"] += 1
        totals["doanh_so"] += ds
        totals["tien_thue_goc"] += tt
        totals["chenh_lech"] += cl
        if st.startswith("Sai"):
            totals["error_count"] += 1
        elif "Cần kiểm tra" in st:
            totals["check_count"] += 1

    return {
        "records": audited_rows,
        "summary_by_status": dict(by_status),
        "summary_by_period": dict(by_period),
        "totals": totals,
    }


def audit_excel_sources(
    path_or_paths,
    invoice_side: Optional[str] = None,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """
    Nạp 1 file, nhiều file hoặc cả thư mục Excel/CSV qua ExcelNormalizer (không gộp/khử dòng
    khác mặt hàng để giữ chi tiết từng dòng) rồi chạy Sổ tay Kiểm tra Thuế suất.
    """
    records = ExcelNormalizer.normalize_multiple_sources(
        path_or_paths,
        deduplicate=False,
        invoice_side=invoice_side,
        log_fn=log_fn,
    )
    if log_fn:
        log_fn(f"[*] Đã nạp {len(records):,} dòng hóa đơn. Đang phân tích thuế suất theo 8 kỳ chính sách...")
    result = audit_invoice_records(records)
    if log_fn:
        t = result["totals"]
        log_fn(
            f"[✓] Hoàn tất rà soát {t['count']:,} dòng: "
            f"{t['error_count']:,} dòng sai thuế suất/số học, "
            f"{t['check_count']:,} dòng cần kiểm tra HĐ gốc, "
            f"Tổng chênh lệch: {t['chenh_lech']:,.0f} VNĐ."
        )
    return result
