# -*- coding: utf-8 -*-
"""
test_suite.py
-------------
Bộ kiểm thử tự động toàn diện (Automated Test Suite) cho VAT Reconciliation Pro v1.1:
1. Test ExcelNormalizer: Kiểm tra chuẩn hóa nhiều file, cả thư mục, workbook nhiều sheet (bảng kê theo cả kỳ hoàn / nhiều năm) và tự động khử trùng lặp khi tải chồng file TCT.
2. Test TaxXmlParser: Kiểm tra đọc 1 file XML và đọc CẢ THƯ MỤC chứa nhiều tờ khai XML nhiều kỳ + tờ khai bổ sung + lọc bỏ tờ khai sắc thuế khác (TNDN/TNCN).
3. Test Reconciler & Exporter: Kiểm tra đối chiếu khớp HĐ, phát hiện lệch tiền, bỏ sót, đối chiếu tổng hợp nhiều kỳ tờ khai và xuất Excel có sheet 'Chi tiết Tờ khai theo Kỳ'.
"""

import os
import sys
import shutil
import tempfile
import openpyxl

from excel_normalizer import ExcelNormalizer
from xml_parser import TaxXmlParser
from reconciler import VatReconciler
from excel_exporter import ReconciliationReportExporter
from mst_lookup import MstLookupEngine, normalize_mst_code, classify_tax_status


def _create_sample_excel(file_path: str, sheets_data: dict):
    wb = openpyxl.Workbook()
    default_ws = wb.active
    for sname, rows in sheets_data.items():
        ws = wb.create_sheet(title=sname)
        for r in rows:
            ws.append(r)
    if len(wb.sheetnames) > 1 and default_ws.title in wb.sheetnames:
        wb.remove(default_ws)
    wb.save(file_path)


def test_excel_normalizer_multi_files_and_folders():
    print("=== 1. TEST EXCEL NORMALIZER (NHIỀU FILE / CẢ THƯ MỤC / NHIỀU SHEET) ===")
    tmp_dir = tempfile.mkdtemp(prefix="vat_test_excel_")
    try:
        # 1. Tạo thư mục chứa 2 file HĐĐT tải từ TCT (Tháng 07 & Tháng 08, có 1 HĐ bị trùng giữa 2 file)
        gdt_dir = os.path.join(tmp_dir, "GDT_MuaVao")
        os.makedirs(gdt_dir, exist_ok=True)

        header = ["STT", "Ký hiệu hóa đơn", "Số hóa đơn", "Ngày lập", "MST người bán", "Tên người bán", "Tổng tiền chưa thuế", "Tổng tiền thuế", "Đơn vị tiền tệ", "Tỷ giá", "Trạng thái hóa đơn"]
        _create_sample_excel(os.path.join(gdt_dir, "TCT_T07_2024.xlsx"), {
            "DanhSach": [
                ["DANH SÁCH HÓA ĐƠN ĐIỆN TỬ MUA VÀO THÁNG 07/2024"],
                header,
                [1, "1C24TAA", "0000101", "15/07/2024", "0100000001", "CTY A", "10,000,000", "1,000,000", "VND", 1, "Hóa đơn mới"],
                [2, "1C24TAB", "0000102", "20/07/2024", "0100000002", "CTY B", "1,000", "80", "USD", 20000, "Hóa đơn thay thế"],
                [3, "1C24TAB", "0000109", "21/07/2024", "0100000002", "CTY B", "50,000,000", "5,000,000", "VND", 1, "Hóa đơn đã bị thay thế"],
                [4, "1C24TAB", "0000110", "22/07/2024", "0100000002", "CTY B", "90,000,000", "9,000,000", "VND", 1, "Hóa đơn đã bị xóa bỏ/hủy bỏ"],
            ]
        })
        _create_sample_excel(os.path.join(gdt_dir, "TCT_T08_2024.xlsx"), {
            "DanhSach": [
                ["DANH SÁCH HÓA ĐƠN ĐIỆN TỬ MUA VÀO THÁNG 08/2024"],
                header,
                # HĐ 102 bị tải trùng sang file tháng 8
                [1, "1C24TAB", "0000102", "20/07/2024", "0100000002", "CTY B", "1,000", "80", "USD", 20000, "Hóa đơn thay thế"],
                [2, "1C24TAC", "0000205", "10/08/2024", "0100000003", "CTY C", "50,000,000", "5,000,000", "VND", 1, "Hóa đơn mới"],
            ]
        })

        gdt_records = ExcelNormalizer.normalize_multiple_sources(gdt_dir, deduplicate=True, invoice_side='in')
        print(f"[*] Quét cả thư mục TCT (lọc 2 HĐ hủy/thay thế, quy đổi USD->VND, khử 1 HĐ trùng): Thu được {len(gdt_records)} HĐ duy nhất.")
        assert len(gdt_records) == 3, f"Kỳ vọng 3 HĐ sau lọc hủy & khử trùng lặp, nhận được {len(gdt_records)}"
        assert sum(r['doanh_so'] for r in gdt_records) == 80000000.0, "Tổng doanh số sau quy đổi 1,000 USD * 20,000 phải là 80,000,000 VND"
        assert sum(r['tien_thue'] for r in gdt_records) == 7600000.0, "Tổng tiền thuế sau quy đổi 80 USD * 20,000 phải là 7,600,000 VND"

        # 2. Tạo file Bảng kê nội bộ cả kỳ hoàn gồm 2 sheet (Sheet Q1_2024 và Sheet Q2_2024) + 1 sheet Bìa
        bk_path = os.path.join(tmp_dir, "BangKe_CaKyHoan_2024.xlsx")
        bk_header = ["Ký hiệu HĐ", "Số HĐ", "Ngày HĐ", "Mã số thuế", "Tên đơn vị", "Doanh số mua chưa có thuế", "Thuế suất", "Thuế GTGT"]
        _create_sample_excel(bk_path, {
            "Bia_HoSo": [["BẢNG KÊ HÓA ĐƠN ĐỀ NGHỊ HOÀN THUẾ"]],
            "Thang_07": [
                bk_header,
                ["1C24TAA", "101", "2024-07-15", "0100000001", "CTY A", 10000000, "10%", 1000000],
                ["1C24TAB", "102", "2024-07-20", "0100000002", "CTY B", 20000000, "8%", 1600000],
            ],
            "Thang_08": [
                bk_header,
                ["1C24TAC", "205", "2024-08-10", "0100000003", "CTY C", 50000000, "10%", 5000000],
            ]
        })

        bk_records = ExcelNormalizer.normalize_multiple_sources(bk_path, deduplicate=False)
        print(f"[*] Quét Bảng kê nhiều sheet (Bỏ qua sheet bìa): Thu được {len(bk_records)} HĐ.")
        assert len(bk_records) == 3, f"Kỳ vọng 3 HĐ từ 2 sheet dữ liệu, nhận được {len(bk_records)}"
        assert sum(r['doanh_so'] for r in bk_records) == 80000000.0
        assert sum(r['tien_thue'] for r in bk_records) == 7600000.0
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    print(">>> PASS: ExcelNormalizer xử lý hoàn hảo nhiều file, cả thư mục và nhiều sheet.\n")


def test_xml_parser_single_and_folder():
    print("=== 2. TEST TAX XML PARSER (1 KỲ & CẢ THƯ MỤC NHIỀU KỲ / BỔ SUNG) ===")
    tmp_dir = tempfile.mkdtemp(prefix="vat_test_xml_")
    try:
        # Kỳ T07/2024: Bản lần đầu (lanKhai=0) và Bản bổ sung lần 2 (soLan=2)
        xml_t07_L0 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu>
    <HSoKhaiThue>
        <TTinChung><TTinTKhaiThue>
            <TKhaiThue><maTKhai>842</maTKhai><tenTKhai>Tờ khai thuế GTGT (01/GTGT)</tenTKhai>
                <KyKKhaiThue><kyKKhai>07/2024</kyKKhai></KyKKhaiThue>
                <soLan>0</soLan><ngayLapTKhai>2024-08-15</ngayLapTKhai>
            </TKhaiThue>
            <NNT><mst>0100000001</mst><tenNNT>CÔNG TY CỔ PHẦN ABC</tenNNT></NNT>
        </TTinTKhaiThue></TTinChung>
        <CTieuTKhaiChinh>
            <ct22>5000000</ct22><ct23>10000000</ct23><ct24>1000000</ct24><ct25>1000000</ct25>
            <ct32>0</ct32><ct33>0</ct33><ct34>0</ct34><ct35>0</ct35><ct43>6000000</ct43>
        </CTieuTKhaiChinh>
    </HSoKhaiThue>
</HSoThueDTu>"""

        xml_t07_L2 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu>
    <HSoKhaiThue>
        <TTinChung><TTinTKhaiThue>
            <TKhaiThue><maTKhai>842</maTKhai><tenTKhai>Tờ khai thuế GTGT (01/GTGT)</tenTKhai>
                <KyKKhaiThue><kyKKhai>07/2024</kyKKhai></KyKKhaiThue>
                <soLan>2</soLan><ngayLapTKhai>2024-09-05</ngayLapTKhai>
            </TKhaiThue>
            <NNT><mst>0100000001</mst><tenNNT>CÔNG TY CỔ PHẦN ABC</tenNNT></NNT>
        </TTinTKhaiThue></TTinChung>
        <CTieuTKhaiChinh>
            <ct22>5000000</ct22><ct23>30000000</ct23><ct24>2600000</ct24><ct25>2600000</ct25>
            <ct32>15000000</ct32><ct33>1500000</ct33><ct34>15000000</ct34><ct35>1500000</ct35><ct43>6100000</ct43>
        </CTieuTKhaiChinh>
        <PLuc><PL01_1_KHBS><ct23>20000000</ct23></PL01_1_KHBS></PLuc>
    </HSoKhaiThue>
</HSoThueDTu>"""

        # Kỳ T08/2024: Bản lần đầu
        xml_t08_L0 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu>
    <HSoKhaiThue>
        <TTinChung><TTinTKhaiThue>
            <TKhaiThue><maTKhai>842</maTKhai><tenTKhai>Tờ khai thuế GTGT (01/GTGT)</tenTKhai>
                <KyKKhaiThue><kyKKhai>08/2024</kyKKhai></KyKKhaiThue>
                <soLan>0</soLan><ngayLapTKhai>2024-09-18</ngayLapTKhai>
            </TKhaiThue>
            <NNT><mst>0100000001</mst><tenNNT>CÔNG TY CỔ PHẦN ABC</tenNNT></NNT>
        </TTinTKhaiThue></TTinChung>
        <CTieuTKhaiChinh>
            <ct22>6100000</ct22><ct23>50000000</ct23><ct24>5000000</ct24><ct25>5000000</ct25>
            <ct32>25000000</ct32><ct33>2500000</ct33><ct34>25000000</ct34><ct35>2500000</ct35><ct43>8600000</ct43>
        </CTieuTKhaiChinh>
    </HSoKhaiThue>
</HSoThueDTu>"""

        # 1 file XML tờ khai TNDN nằm lẫn trong cùng thư mục -> phải tự động lọc bỏ
        xml_tndn = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu>
    <HSoKhaiThue>
        <TTinChung><TTinTKhaiThue>
            <TKhaiThue><maTKhai>892</maTKhai><tenTKhai>Tờ khai quyết toán thuế TNDN (03/TNDN)</tenTKhai></TKhaiThue>
        </TTinTKhaiThue></TTinChung>
    </HSoKhaiThue>
</HSoThueDTu>"""

        with open(os.path.join(tmp_dir, "GTGT_T07_L0.xml"), "w", encoding="utf-8") as f: f.write(xml_t07_L0)
        with open(os.path.join(tmp_dir, "GTGT_T07_L2.xml"), "w", encoding="utf-8") as f: f.write(xml_t07_L2)
        with open(os.path.join(tmp_dir, "GTGT_T08_L0.xml"), "w", encoding="utf-8") as f: f.write(xml_t08_L0)
        with open(os.path.join(tmp_dir, "TNDN_2024.xml"), "w", encoding="utf-8") as f: f.write(xml_tndn)

        agg = TaxXmlParser.parse_multiple_vat_returns(tmp_dir)
        assert agg is not None
        print(f"[*] Tổng hợp thư mục XML: Quét {agg['total_xml_scanned']} XML GTGT -> Chốt {agg['effective_periods_count']} kỳ ({agg['ky_tinh_thue']})")
        assert agg['total_xml_scanned'] == 3, "Phải lọc bỏ file TNDN, chỉ nhận 3 file GTGT"
        assert agg['effective_periods_count'] == 2, "Phải chốt đúng 2 kỳ (07/2024 và 08/2024)"
        assert agg['ct23'] == 80000000.0, f"Tổng [23] phải là 30tr (T07_L2) + 50tr (T08_L0) = 80tr, nhận được {agg['ct23']}"
        assert agg['ct24'] == 7600000.0, f"Tổng [24] phải là 2.6tr + 5tr = 7.6tr, nhận được {agg['ct24']}"
        assert agg['ct32'] == 40000000.0, f"Tổng [32] phải là 15tr + 25tr = 40tr, nhận được {agg['ct32']}"
        assert agg['ct22'] == 5000000.0, "[22] đầu giai đoạn phải là 5tr"
        assert agg['ct43'] == 8600000.0, "[43] cuối giai đoạn phải là 8.6tr"
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    print(">>> PASS: TaxXmlParser tự động chọn bản bổ sung cuối cùng và cộng gộp nhiều kỳ chuẩn xác.\n")


def test_reconciler_and_export():
    print("=== 3. TEST RECONCILER & EXPORTER (ĐA KỲ) ===")
    gdt_invoices = [
        {'ky_hieu': '1C24TAC', 'so_hd': '00004671', 'ngay_hd': '2024-07-17', 'mst': '0100000001', 'ten_doi_tac': 'CTY A', 'doanh_so': 30000000.0, 'tien_thue': 2600000.0, 'dien_giai': 'HĐ kỳ T07'},
        {'ky_hieu': '1K24THN', 'so_hd': '00036822', 'ngay_hd': '2024-08-22', 'mst': '0100000002', 'ten_doi_tac': 'CTY B', 'doanh_so': 50000000.0, 'tien_thue': 5000000.0, 'dien_giai': 'HĐ kỳ T08'},
        {'ky_hieu': '1K24THN', 'so_hd': '00099999', 'ngay_hd': '2024-08-25', 'mst': '0100000003', 'ten_doi_tac': 'CTY C', 'doanh_so': 500000.0, 'tien_thue': 50000.0, 'dien_giai': 'HĐ bỏ sót trên bảng kê'}
    ]
    
    internal_invoices = [
        {'ky_hieu': '1C24TAC', 'so_hd': '4671', 'ngay_hd': '2024-07-17', 'mst': '0100000001', 'ten_doi_tac': 'CTY A', 'doanh_so': 30000000.0, 'tien_thue': 2600000.0, 'dien_giai': 'HĐ kỳ T07 (Khớp 100%)'},
        {'ky_hieu': '1K24THN', 'so_hd': '36822', 'ngay_hd': '2024-08-22', 'mst': '0100000002', 'ten_doi_tac': 'CTY B', 'doanh_so': 50000000.0, 'tien_thue': 4900000.0, 'dien_giai': 'Lệch tiền thuế nội bộ nhập nhầm'},
        {'ky_hieu': '2K24THN', 'so_hd': '00088888', 'ngay_hd': '2024-08-28', 'mst': '0109999999', 'ten_doi_tac': 'CTY D', 'doanh_so': 2000000.0, 'tien_thue': 200000.0, 'dien_giai': 'Chỉ có ở nội bộ'}
    ]
    
    res = VatReconciler.match_invoices(gdt_invoices, internal_invoices, match_type="Đầu vào")
    s = res['summary']
    assert s['matched_count'] == 1
    assert s['diff_amount_count'] == 1
    assert s['only_in_gdt_count'] == 1
    assert s['only_in_internal_count'] == 1
    
    mock_vat_return = {
        'ten_nnt': 'CÔNG TY CỔ PHẦN ABC', 'ma_so_thue': '0100000001',
        'ky_tinh_thue': '07/2024 -> 08/2024 (2 kỳ)', 'lan_ke_khai': 'Chốt bản cuối mỗi kỳ (2 kỳ)',
        'ct23': 80000000.0, 'ct24': 7600000.0, 'ct25': 7600000.0,
        'ct26': 0, 'ct29': 0, 'ct30': 0, 'ct31': 0, 'ct32': 0, 'ct33': 0, 'ct32a': 0, 'ct34': 0, 'ct35': 0,
        'periods_detail': [
            {'period_key': '07/2024', 'lan_ke_khai': 2, 'ngay_nop': '2024-09-05', 'file_name': 'GTGT_T07_L2.xml', 'ct22': 5000000, 'ct23': 30000000, 'ct24': 2600000, 'ct25': 2600000, 'ct43': 6100000},
            {'period_key': '08/2024', 'lan_ke_khai': 0, 'ngay_nop': '2024-09-18', 'file_name': 'GTGT_T08_L0.xml', 'ct22': 6100000, 'ct23': 50000000, 'ct24': 5000000, 'ct25': 5000000, 'ct43': 8600000},
        ]
    }
    
    ret_rec = VatReconciler.reconcile_with_vat_return(gdt_invoices[:2], [], mock_vat_return)
    assert ret_rec['is_perfect_match'] is True
    
    with tempfile.TemporaryDirectory() as tmp_dir:
        out_file = os.path.join(tmp_dir, "test_output_report.xlsx")
        ReconciliationReportExporter.export_report(out_file, in_reconciliation=res, return_reconciliation=ret_rec)
        assert os.path.exists(out_file)
        wb = openpyxl.load_workbook(out_file, read_only=True)
        sheet_names = wb.sheetnames
        wb.close()
        print(f"[*] Sheets xuất ra: {sheet_names}")
        assert 'Đối chiếu Tờ khai GTGT' in sheet_names
        assert 'Chi tiết Tờ khai theo Kỳ' in sheet_names
        assert 'Đối chiếu Đầu vào' in sheet_names
    
    print(">>> PASS: Thuật toán đối chiếu và xuất báo cáo Excel đa kỳ hoạt động hoàn hảo.\n")


def test_mst_lookup_and_directory_export():
    print("=== 4. TEST MST DIRECTORY LOOKUP & EXCEL EXPORT ===")
    # 1. Kiểm tra chuẩn hóa MST 10 số, 13 số, bù số 0 ở đầu
    assert normalize_mst_code("100109106") == "0100109106"
    assert normalize_mst_code("0100109106001") == "0100109106-001"
    assert normalize_mst_code("0100109106-001") == "0100109106-001"

    # 2. Kiểm tra trích xuất MST từ văn bản và từ file Excel bảng kê
    txt = "0100109106, 0300588569; 0100109106-001\n0100109106"
    extracted = MstLookupEngine.extract_msts_from_text(txt)
    assert extracted == ["0100109106", "0300588569", "0100109106-001"]

    # 3. Kiểm tra phân loại rủi ro tình trạng hoạt động
    r_ok, _ = classify_tax_status("NNT đang hoạt động (đã được cấp GCN ĐKT)")
    assert "An toàn" in r_ok
    r_high1, _ = classify_tax_status("NNT không hoạt động tại địa chỉ đã đăng ký")
    assert "RỦI RO CAO" in r_high1
    r_high2, _ = classify_tax_status("NNT ngừng HĐ nhưng chưa hoàn thành thủ tục chấm dứt hiệu lực MST")
    assert "RỦI RO CAO" in r_high2

    # 4. Kiểm tra xuất file Excel Danh bạ MST từ kết quả mẫu
    sample_results = [
        {
            "mst": "0100000001",
            "ten_nnt": "CÔNG TY CỔ PHẦN MẪU A",
            "ten_quoc_te": "SAMPLE A CORP",
            "ten_viet_tat": "SAMPLE A",
            "dia_chi": "Số 1 Đường Mẫu, Quận Cầu Giấy, Hà Nội",
            "nguoi_dai_dien": "Nguyễn Văn A",
            "tinh_trang": "NNT đang hoạt động",
            "phan_loai_rui_ro": "Đang hoạt động (An toàn)",
            "khuyen_nghi": "Đủ điều kiện trạng thái MST đang hoạt động bình thường.",
            "nguon_du_lieu": "GDT (gdt.gov.vn)",
            "cap_nhat_gdt": "2026-11-10",
            "found": True,
        },
        {
            "mst": "0100000002-001",
            "ten_nnt": "CHI NHÁNH CÔNG TY MẪU B",
            "ten_quoc_te": "",
            "ten_viet_tat": "",
            "dia_chi": "Số 2 Đường Mẫu, TP Hồ Chí Minh",
            "nguoi_dai_dien": "",
            "tinh_trang": "NNT không hoạt động tại địa chỉ đã đăng ký",
            "phan_loai_rui_ro": "RỦI RO CAO (Bỏ địa chỉ ĐKKD)",
            "khuyen_nghi": "Cảnh báo: NNT bỏ địa chỉ kinh doanh!",
            "nguon_du_lieu": "GDT (gdt.gov.vn)",
            "cap_nhat_gdt": "2026-11-16",
            "found": True,
        },
    ]

    with tempfile.TemporaryDirectory() as tmp_dir:
        out_path = os.path.join(tmp_dir, "DanhBa_MST_Test.xlsx")
        MstLookupEngine.export_directory_to_excel(sample_results, out_path)
        assert os.path.exists(out_path)
        wb = openpyxl.load_workbook(out_path, read_only=True)
        assert "Danh bạ Doanh nghiệp (MST)" in wb.sheetnames
        ws = wb["Danh bạ Doanh nghiệp (MST)"]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        assert len(rows) >= 6
        assert rows[4][1] == "0100000001"
        assert rows[5][1] == "0100000002-001"

    print(">>> PASS: Tra cứu Danh bạ Mã số thuế & Xuất Excel cảnh báo rủi ro hoạt động hoàn hảo.\n")


def test_mst_normalization_and_risk_formulas():
    print("=== 5. TEST CHUẨN HÓA MST & RỦI RO TRÙNG 4ĐK / TỔNG CÙNG NGÀY (20TR/5TR) ===")
    import tempfile
    from excel_normalizer import normalize_mst

    assert normalize_mst("310000999") == "0310000999"
    assert normalize_mst("0310000999") == "0310000999"
    assert normalize_mst("310000999001") == "0310000999-001"
    assert normalize_mst("0310000999001") == "0310000999-001"
    assert normalize_mst("0310000999-001") == "0310000999-001"

    sample_nb = [
        {'so_hd': '101', 'ky_hieu': '1C25TAA', 'ngay_hd': '2025-05-10', 'mst': '0310000999', 'ten_doi_tac': 'NCC GIA LAP A', 'doanh_so': 20_000_000, 'tien_thue': 2_000_000, 'tong_tien': 22_000_000},
        {'so_hd': '101', 'ky_hieu': '1C25TAA', 'ngay_hd': '2025-05-10', 'mst': '0310000999', 'ten_doi_tac': 'NCC GIA LAP A', 'doanh_so': 20_000_000, 'tien_thue': 2_000_000, 'tong_tien': 22_000_000},
        {'so_hd': '201', 'ky_hieu': '1C25TBB', 'ngay_hd': '2025-07-15', 'mst': '0310000888', 'ten_doi_tac': 'NCC GIA LAP B', 'doanh_so': 2_800_000, 'tien_thue': 224_000, 'tong_tien': 3_024_000},
        {'so_hd': '202', 'ky_hieu': '1C25TBB', 'ngay_hd': '2025-07-15', 'mst': '0310000888', 'ten_doi_tac': 'NCC GIA LAP B', 'doanh_so': 2_500_000, 'tien_thue': 200_000, 'tong_tien': 2_700_000},
        {'so_hd': '301', 'ky_hieu': '1C25TCC', 'ngay_hd': '2025-07-20', 'mst': '0310000777', 'ten_doi_tac': 'NCC GIA LAP C', 'doanh_so': 3_000_000, 'tien_thue': 300_000, 'tong_tien': 3_300_000},
    ]
    res = VatReconciler.match_invoices([], sample_nb, match_type="Đầu vào")
    risk = res['risk_analysis']
    assert risk['duplicate_count'] == 2
    assert risk['over_threshold_count'] == 4
    assert risk['split_same_day_count'] == 2
    assert len(risk['flagged_rows']) == 4

    with tempfile.TemporaryDirectory() as tmpdir:
        out_x = os.path.join(tmpdir, "risk_test.xlsx")
        ReconciliationReportExporter.export_report(out_x, in_reconciliation=res)
        wb = openpyxl.load_workbook(out_x, data_only=False)
        assert 'Rủi ro Trùng HĐ & TTNH' in wb.sheetnames
        ws_r = wb['Rủi ro Trùng HĐ & TTNH']
        assert str(ws_r['K5'].value).startswith("=COUNTIFS(")
        assert str(ws_r['L5'].value).startswith("=SUMIFS(")
        assert str(ws_r['N5'].value).startswith("=IF(")
        assert ws_r['M5'].value == 20_000_000
        assert ws_r['M7'].value == 5_000_000
    print(">>> PASS: Chuẩn hóa MST & Rà soát trùng 4ĐK / Tổng cùng ngày 20tr-5tr hoạt động chính xác 100%.\n")


def test_output_rate_check_and_adj_37_38():
    print("=== 6. TEST KIỂM TRA NHÂN SAI THUẾ SUẤT BÁN RA & ĐỐI CHIẾU [37]/[38] ===")
    import tempfile
    out_invoices = [
        {'so_hd': '001', 'ngay_hd': '2025-02-10', 'doanh_so': 100_000_000, 'thue_suat_float': 0.05, 'thue_suat_text': '5%', 'tien_thue': 8_000_000},  # Sai! 5% của 100tr phải là 5tr
    ]
    mock_vat = {
        'ten_nnt': 'CTY GIA LAP VAT', 'ma_so_thue': '0310000777', 'ky_tinh_thue': 'T01-T02/2025 (2 kỳ)',
        'ct23': 0, 'ct24': 0, 'ct25': 0, 'ct26': 0, 'ct29': 0,
        'ct30': 100_000_000, 'ct31': 8_000_000,
        'ct32': 200_000_000, 'ct33': 25_000_000,  # > 10% (20tr)!
        'ct32a': 0, 'ct34': 300_000_000, 'ct35': 33_000_000,
        'ct37': 1_500_000, 'ct38': 4_000_000,
        'periods_detail': [
            {'period_key': '01/2025', 'lan_ke_khai': 0, 'ngay_nop': '2025-02-18', 'file_name': 't01.xml',
             'ct22': 0, 'ct23': 0, 'ct24': 0, 'ct25': 0, 'ct26': 0, 'ct29': 0,
             'ct30': 100_000_000, 'ct31': 8_000_000, 'ct32': 0, 'ct33': 0, 'ct34': 100_000_000, 'ct35': 8_000_000,
             'ct40': 8_000_000, 'ct43': 0, 'ct37': 1_500_000, 'ct38': 0},
            {'period_key': '02/2025', 'lan_ke_khai': 0, 'ngay_nop': '2025-03-19', 'file_name': 't02.xml',
             'ct22': 0, 'ct23': 0, 'ct24': 0, 'ct25': 0, 'ct26': 0, 'ct29': 0,
             'ct30': 0, 'ct31': 0, 'ct32': 200_000_000, 'ct33': 25_000_000, 'ct34': 200_000_000, 'ct35': 25_000_000,
             'ct40': 25_000_000, 'ct43': 0, 'ct37': 0, 'ct38': 4_000_000},
        ],
    }
    ret_rec = VatReconciler.reconcile_with_vat_return([], out_invoices, mock_vat)
    rc = ret_rec['rate_check']
    assert rc['err_5_pct'] is True
    assert rc['diff_5_pct'] == 3_000_000
    assert rc['err_10_pct'] is True
    assert rc['net_adj_38_37'] == 2_500_000
    assert rc['output_rate_error_count'] == 1

    with tempfile.TemporaryDirectory() as tmpdir:
        out_x = os.path.join(tmpdir, "rate_37_38.xlsx")
        ReconciliationReportExporter.export_report(out_x, return_reconciliation=ret_rec)
        wb = openpyxl.load_workbook(out_x, data_only=False)
        ws_sum = wb['Đối chiếu Tờ khai GTGT']
        codes = [ws_sum.cell(r, 1).value for r in range(5, ws_sum.max_row + 1)]
        for expected in ('[37]', '[38]', 'KT-TS5', 'KT-TS10', '[38]-[37]'):
            assert expected in codes, f"Thiếu dòng {expected} trên Đối chiếu Tờ khai GTGT"

        ws_per = wb['Chi tiết Tờ khai theo Kỳ']
        assert ws_per['T4'].value == '[37] ĐC giảm kỳ trước'
        assert ws_per['U4'].value == '[38] ĐC tăng kỳ trước'
        assert ws_per['T5'].value == 1_500_000
        assert ws_per['U6'].value == 4_000_000
        assert ws_per['V5'].value == '=U5-T5'
        assert ws_per['W5'].value == '=M5-ROUND(L5*0.05,0)'
        assert str(ws_per['X5'].value).startswith('=IF(')
    print(">>> PASS: Kiểm tra nhân sai thuế suất bán ra & đối chiếu [37]/[38] hoạt động chính xác 100%.\n")


def test_vat_rate_auditor_and_export():
    print("=== 7. TEST SỔ TAY KIỂM TRA THUẾ SUẤT GTGT (8 KỲ CHÍNH SÁCH) & XUẤT EXCEL ===")
    import datetime
    import zipfile
    import xml.etree.ElementTree as ET
    from vat_rate_auditor import audit_invoice_records, audit_excel_sources
    from excel_exporter import ReconciliationReportExporter

    sample_records = [
        # 1. Trước 01/02/2022 -> 10% (Đúng)
        {
            'so_hd': '0000101', 'ky_hieu': '1C21TAA', 'ngay_hd': '15/12/2021',
            'ngay_hd_date': datetime.date(2021, 12, 15), 'mst': '0100000001',
            'ten_doi_tac': 'NCC Gia Lap A', 'dien_giai': 'Phí vận chuyển hàng hóa',
            'doanh_so': 10_000_000.0, 'thue_suat_float': 0.10, 'thue_suat_text': '10%',
            'tien_thue': 1_000_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 2. Kỳ NĐ 15/2022 (2022) - Vận chuyển nhưng kê 10% -> Sai - Đáng lẽ 8%, lệch +200,000
        {
            'so_hd': '0000102', 'ky_hieu': '1C22TAA', 'ngay_hd': '15/03/2022',
            'ngay_hd_date': datetime.date(2022, 3, 15), 'mst': '0100000002',
            'ten_doi_tac': 'NCC Gia Lap B', 'dien_giai': 'Cước vận chuyển nội địa',
            'doanh_so': 10_000_000.0, 'thue_suat_float': 0.10, 'thue_suat_text': '10%',
            'tien_thue': 1_000_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 3. Khoảng chuyển tiếp 01/01-30/06/2023 -> 10% (Đúng)
        {
            'so_hd': '0000103', 'ky_hieu': '1C23TAA', 'ngay_hd': '20/04/2023',
            'ngay_hd_date': datetime.date(2023, 4, 20), 'mst': '0100000003',
            'ten_doi_tac': 'NCC Gia Lap C', 'dien_giai': 'Văn phòng phẩm giấy in A4',
            'doanh_so': 5_000_000.0, 'thue_suat_float': 0.10, 'thue_suat_text': '10%',
            'tien_thue': 500_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 4. Kỳ NĐ 44/2023 - Viễn thông thuộc Phụ lục I -> giữ 10% (Đúng)
        {
            'so_hd': '0000104', 'ky_hieu': '1C23TBB', 'ngay_hd': '10/09/2023',
            'ngay_hd_date': datetime.date(2023, 9, 10), 'mst': '0100000004',
            'ten_doi_tac': 'NCC Gia Lap D', 'dien_giai': 'Cước internet cáp quang doanh nghiệp',
            'doanh_so': 2_000_000.0, 'thue_suat_float': 0.10, 'thue_suat_text': '10%',
            'tien_thue': 200_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 5. Kỳ NĐ 94/2023 - Nước sạch sinh hoạt -> ưu tiên 5%, kê 10% -> Sai - Đáng lẽ 5%
        {
            'so_hd': '0000105', 'ky_hieu': '1C24TAA', 'ngay_hd': '12/02/2024',
            'ngay_hd_date': datetime.date(2024, 2, 12), 'mst': '0100000005',
            'ten_doi_tac': 'NCC Gia Lap E', 'dien_giai': 'Tiền nước sạch sinh hoạt tháng 02',
            'doanh_so': 1_000_000.0, 'thue_suat_float': 0.10, 'thue_suat_text': '10%',
            'tien_thue': 100_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 6. Kỳ NĐ 72/2024 - Dịch vụ quảng cáo -> 8% (Đúng)
        {
            'so_hd': '0000106', 'ky_hieu': '1C24TBB', 'ngay_hd': '15/08/2024',
            'ngay_hd_date': datetime.date(2024, 8, 15), 'mst': '0100000006',
            'ten_doi_tac': 'NCC Gia Lap F', 'dien_giai': 'Dịch vụ marketing và quảng cáo',
            'doanh_so': 20_000_000.0, 'thue_suat_float': 0.08, 'thue_suat_text': '8%',
            'tien_thue': 1_600_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 7. Kỳ NĐ 180/2024 - Phần mềm SaaS / Hosting -> Phụ lục I (10%) nhưng kê 8% -> Sai - Đáng lẽ 10%
        {
            'so_hd': '0000107', 'ky_hieu': '1C25TAA', 'ngay_hd': '18/03/2025',
            'ngay_hd_date': datetime.date(2025, 3, 18), 'mst': '0100000007',
            'ten_doi_tac': 'NCC Gia Lap G', 'dien_giai': 'Thuê dịch vụ hosting và tên miền',
            'doanh_so': 10_000_000.0, 'thue_suat_float': 0.08, 'thue_suat_text': '8%',
            'tien_thue': 800_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
        # 8. Kỳ NĐ 174/2025 (từ 01/07/2025) - Khách sạn lưu trú -> 8% (Đúng)
        {
            'so_hd': '0000108', 'ky_hieu': '1C25TBB', 'ngay_hd': '25/09/2025',
            'ngay_hd_date': datetime.date(2025, 9, 25), 'mst': '0100000008',
            'ten_doi_tac': 'NCC Gia Lap H', 'dien_giai': 'Dịch vụ lưu trú khách sạn công tác',
            'doanh_so': 5_000_000.0, 'thue_suat_float': 0.08, 'thue_suat_text': '8%',
            'tien_thue': 400_000.0, 'source_file': 'sample.xlsx', 'source_sheet': 'Sheet1',
        },
    ]

    res = audit_invoice_records(sample_records)
    recs = res['records']
    assert len(recs) == 8
    assert recs[0]['ket_qua_kiem_tra'] == 'Đúng (10%)'
    assert recs[1]['ket_qua_kiem_tra'] == 'Sai - Đáng lẽ 8%' and recs[1]['chenh_lech_thue'] == 200_000
    assert recs[2]['ket_qua_kiem_tra'] == 'Đúng (10%)'
    assert recs[3]['ket_qua_kiem_tra'] == 'Đúng (10%)' and 'Phụ lục I' in recs[3]['can_cu_phap_ly']
    assert recs[4]['ket_qua_kiem_tra'] == 'Sai - Đáng lẽ 5%' and recs[4]['chenh_lech_thue'] == 50_000
    assert recs[5]['ket_qua_kiem_tra'] == 'Đúng (8%)'
    assert recs[6]['ket_qua_kiem_tra'] == 'Sai - Đáng lẽ 10%' and recs[6]['chenh_lech_thue'] == -200_000
    assert recs[7]['ket_qua_kiem_tra'] == 'Đúng (8%)' and 'NĐ 174/2025' in recs[7]['ky_chinh_sach']

    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_in = os.path.join(tmpdir, 'input_rate_test.xlsx')
        wb_in = openpyxl.Workbook()
        ws_in = wb_in.active
        ws_in.append(['STT', 'Số HĐ', 'Ngày HĐ', 'MST', 'Tên đối tác', 'Diễn giải', 'Tiền hàng', 'Thuế suất', 'Tiền thuế'])
        ws_in.append([1, '0000102', '15/03/2022', '0100000002', 'NCC Gia Lap B', 'Cước vận chuyển nội địa', 10_000_000, 0.10, 1_000_000])
        wb_in.save(xlsx_in)

        file_res = audit_excel_sources(xlsx_in)
        assert file_res['totals']['count'] == 1
        assert file_res['totals']['error_count'] == 1

        out_xlsx = os.path.join(tmpdir, 'rate_audit_out.xlsx')
        ReconciliationReportExporter.export_vat_rate_audit_report(res, out_xlsx)
        assert os.path.exists(out_xlsx)

        # Kiểm tra toàn vẹn XML của file .xlsx xuất ra
        with zipfile.ZipFile(out_xlsx, 'r') as zf:
            xml_names = [n for n in zf.namelist() if n.endswith('.xml') or n.endswith('.rels')]
            assert len(xml_names) > 0
            for xf in xml_names:
                ET.fromstring(zf.read(xf))

        wb_out = openpyxl.load_workbook(out_xlsx, data_only=True)
        assert wb_out.sheetnames == ['Tổng hợp Thuế suất', 'Chi tiết Thuế suất']
        assert wb_out['Chi tiết Thuế suất'].max_row == 4 + 8
        wb_out.close()

    print(">>> PASS: Sổ tay Kiểm tra Thuế suất GTGT (8 kỳ chính sách) & Xuất Excel hợp lệ XML 100%.\n")


def test_taxpayer_status_directory_screening():
    print("=== 8. TEST RÀ SOÁT RỦI RO HÓA ĐƠN THEO DANH BẠ TRẠNG THÁI NNT ===")
    import datetime
    import zipfile
    import xml.etree.ElementTree as ET
    from taxpayer_status_checker import load_taxpayer_directory, screen_invoices_against_directory
    from excel_exporter import ReconciliationReportExporter

    with tempfile.TemporaryDirectory() as tmpdir:
        dir_xlsx = os.path.join(tmpdir, 'danh_ba_nnt_gia_lap.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(['STT', 'Mã số thuế', 'Người nộp thuế', 'Tên người nộp thuế', 'Tình trạng hoạt động', 'Ngày ngừng/thay đổi', 'Địa chỉ'])
        ws.append([1, '0100000001', 'MA_KHONG_PHAI_TEN_1', 'Cong ty Gia Lap A', 'Đang hoạt động (đã được cấp GCN ĐKT)', '', 'Ha Noi'])
        ws.append([2, '0100000002', 'MA_KHONG_PHAI_TEN_2', 'Cong ty Gia Lap B', 'NNT không hoạt động tại địa chỉ đã đăng ký', '2024-05-01', 'TP HCM'])
        ws.append([3, '0100000003', 'MA_KHONG_PHAI_TEN_3', 'Cong ty Gia Lap C', 'Tạm ngừng kinh doanh có thời hạn', '2024-06-01', 'Da Nang'])
        wb.save(dir_xlsx)

        dir_map = load_taxpayer_directory(dir_xlsx)
        assert len(dir_map) == 3
        assert dir_map['0100000001']['ten_nnt'] == 'Cong ty Gia Lap A'
        assert 'An toàn' in dir_map['0100000001']['rui_ro']
        assert 'RỦI RO CAO' in dir_map['0100000002']['rui_ro']
        assert 'CẢNH BÁO' in dir_map['0100000003']['rui_ro']

        in_invoices = [
            {
                'so_hd': '0000001', 'ky_hieu': '1C24TAA', 'ngay_hd': '10/04/2024',
                'ngay_hd_date': datetime.date(2024, 4, 10), 'mst': '0100000001',
                'ten_doi_tac': 'Cong ty Gia Lap A', 'doanh_so': 10_000_000.0, 'tien_thue': 1_000_000.0,
                'source_file': 'hd_in.xlsx',
            },
            {
                'so_hd': '0000002', 'ky_hieu': '1C24TBB', 'ngay_hd': '15/06/2024',
                'ngay_hd_date': datetime.date(2024, 6, 15), 'mst': '0100000002',
                'ten_doi_tac': 'Cong ty Gia Lap B', 'doanh_so': 25_000_000.0, 'tien_thue': 2_500_000.0,
                'source_file': 'hd_in.xlsx',
            },
            {
                'so_hd': '0000003', 'ky_hieu': '1C24TCC', 'ngay_hd': '20/06/2024',
                'ngay_hd_date': datetime.date(2024, 6, 20), 'mst': '0100000003',
                'ten_doi_tac': 'Cong ty Gia Lap C', 'doanh_so': 5_000_000.0, 'tien_thue': 500_000.0,
                'source_file': 'hd_in.xlsx',
            },
            {
                'so_hd': '0000004', 'ky_hieu': '1C24TDD', 'ngay_hd': '25/06/2024',
                'ngay_hd_date': datetime.date(2024, 6, 25), 'mst': '0109999999',
                'ten_doi_tac': 'Cong ty Ngoai Danh Ba', 'doanh_so': 3_000_000.0, 'tien_thue': 300_000.0,
                'source_file': 'hd_in.xlsx',
            },
        ]

        res = screen_invoices_against_directory([('Đầu vào', in_invoices)], dir_map)
        t = res['totals']
        assert t['total_invoices'] == 4
        assert t['safe_count'] == 1
        assert t['high_risk_count'] == 1
        assert t['warn_count'] == 1
        assert t['missing_count'] == 1
        assert 'RỦI RO ĐẶC BIỆT CAO' in res['flagged_rows'][0]['ket_qua_rui_ro']

        out_xlsx = os.path.join(tmpdir, 'bao_cao_nnt_risk.xlsx')
        ReconciliationReportExporter.export_report(out_xlsx, nnt_risk_report=res)
        with zipfile.ZipFile(out_xlsx, 'r') as zf:
            for xf in [n for n in zf.namelist() if n.endswith('.xml') or n.endswith('.rels')]:
                ET.fromstring(zf.read(xf))
        wb_out = openpyxl.load_workbook(out_xlsx, data_only=True)
        assert 'Rủi ro Trạng thái NNT' in wb_out.sheetnames
        wb_out.close()

    print(">>> PASS: Rà soát rủi ro hóa đơn theo Danh bạ Trạng thái NNT & Xuất Excel hợp lệ XML 100%.\n")


def test_ocr_worker_and_hddt_downloader():
    print("=== 9. TEST OCR WORKER SUBPROCESS & HDDT DOWNLOADER (MOCK) ===")
    import datetime
    import tempfile
    from unittest.mock import MagicMock
    from ocr_worker import OcrWorkerClient, svg_to_pil_image
    from hddt_downloader import HddtDownloader, split_date_ranges

    # 1. Test SVG rasterizer + subprocess OCR Worker
    svg = "<svg width='160' height='40' viewBox='0 0 160 40'><path d='M10 30 L20 10 L30 30' stroke='#000' fill='none' stroke-width='2'/></svg>"
    img = svg_to_pil_image(svg)
    assert img.size == (320, 80)

    worker = OcrWorkerClient()
    try:
        res_text = worker.solve_captcha(svg)
        assert isinstance(res_text, str)
    finally:
        worker.close()

    # 2. Test split_date_ranges qua nhiều tháng
    chunks = split_date_ranges(datetime.date(2025, 1, 15), datetime.date(2025, 3, 10))
    assert chunks == [
        (datetime.date(2025, 1, 15), datetime.date(2025, 1, 31)),
        (datetime.date(2025, 2, 1), datetime.date(2025, 2, 28)),
        (datetime.date(2025, 3, 1), datetime.date(2025, 3, 10)),
    ]

    # 3. Test HddtDownloader retry CAPTCHA + auto re-login 401 + export Excel
    mock_ocr = MagicMock()
    mock_ocr.solve_captcha.side_effect = ["AB", "ABC123", "XYZ789"]

    mock_session = MagicMock()
    mock_session.headers = {}

    cap_resp = MagicMock(status_code=200)
    cap_resp.json.return_value = {"key": "k1", "content": svg}
    auth_resp = MagicMock(status_code=200)
    auth_resp.json.return_value = {"token": "tok_dummy_1"}

    inv_401 = MagicMock(status_code=401, text="Unauthorized")
    inv_ok = MagicMock(status_code=200)
    inv_ok.json.return_value = {
        "datas": [
            {
                "khmshdon": "1",
                "khhdon": "C25TAA",
                "shdon": "0000101",
                "tdlap": "2025-01-20T10:00:00",
                "nbmst": "0100000001",
                "nbten": "Cong ty Mau A",
                "nmmst": "0100000002",
                "nmten": "Cong ty Mau B",
                "tgtcthue": 10_000_000,
                "tgtthue": 800_000,
                "tgtttbso": 10_800_000,
                "tthai": 1,
            }
        ],
        "state": None,
    }
    inv_empty = MagicMock(status_code=200)
    inv_empty.json.return_value = {"datas": [], "state": None}

    mock_session.get.return_value = cap_resp
    mock_session.post.return_value = auth_resp
    mock_session.request.side_effect = [inv_401, inv_ok, inv_empty]

    dl = HddtDownloader(ocr_client=mock_ocr, session=mock_session)
    token = dl.login("0100000002", "dummy_pass_only_for_test")
    assert token == "tok_dummy_1"

    rows = dl.download_invoices(
        "purchase",
        datetime.date(2025, 1, 1),
        datetime.date(2025, 1, 31),
        include_sco=True,
    )
    assert len(rows) == 1
    assert rows[0]["nbmst"] == "0100000001"
    assert rows[0]["tgtthue"] == 800_000.0

    with tempfile.TemporaryDirectory() as tmpdir:
        out_xlsx = os.path.join(tmpdir, "hddt_mock.xlsx")
        dl.export_to_excel(rows, out_xlsx)
        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        assert "DanhSachHoaDon" in wb.sheetnames
        assert wb["DanhSachHoaDon"].cell(4, 6).value == "0100000001"
        wb.close()

    print(">>> PASS: OCR Worker subprocess & HDDT Downloader (retry + 401 reauth + Excel) hoạt động hoàn hảo.\n")


def test_independent_main_mst_status_flow():
    print("=== 10. TEST LUỒNG TRANG_THAI_MST_CHINH ĐỘC LẬP (TÁCH RIÊNG CCCD) ===")
    import tempfile
    from mst_lookup import MstLookupEngine

    mixed_codes = ["0100000001", "0100000001-001", "001090000001", "0100000002", "036195000123"]
    main_msts, skipped = MstLookupEngine.filter_main_msts(mixed_codes)
    assert main_msts == ["0100000001", "0100000001-001", "0100000002"]
    assert skipped == ["001090000001", "036195000123"]

    mock_results = [
        {
            "mst": "0100000001",
            "ten_cong_ty": "Cong ty Gia Lap Mot",
            "tinh_trang": "NNT đang hoạt động",
            "phan_loai_rui_ro": "An toàn (Đang hoạt động)",
            "dia_chi": "Ha Noi",
            "khuyen_nghi": "Hợp lệ",
            "nguon_du_lieu": "Mock GDT",
        },
        {
            "mst": "0100000002",
            "ten_cong_ty": "Cong ty Gia Lap Hai",
            "tinh_trang": "NNT không hoạt động tại địa chỉ đã đăng ký",
            "phan_loai_rui_ro": "RỦI RO CAO - Bỏ địa chỉ kinh doanh",
            "dia_chi": "TP HCM",
            "khuyen_nghi": "Kiểm tra hóa đơn gốc",
            "nguon_du_lieu": "Mock GDT",
        },
    ]

    with tempfile.TemporaryDirectory() as tmpdir:
        out_xlsx = os.path.join(tmpdir, "trang_thai_mst_chinh.xlsx")
        MstLookupEngine.export_main_mst_status_excel(mock_results, out_xlsx, skipped_cccd=skipped)
        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        assert "TRANG_THAI_MST_CHINH" in wb.sheetnames
        assert "BoQua_CCCD" in wb.sheetnames
        ws = wb["TRANG_THAI_MST_CHINH"]
        assert ws.cell(5, 2).value == "0100000001"
        assert ws.cell(6, 2).value == "0100000002"
        assert wb["BoQua_CCCD"].cell(2, 2).value == "001090000001"
        wb.close()

    print(">>> PASS: Luồng TRANG_THAI_MST_CHINH độc lập tách riêng CCCD & xuất Excel chuẩn xác 100%.\n")


def test_period_selection_and_same_period_reconciliation():
    print("=== 11. TEST CHỌN KỲ ĐỐI CHIẾU ĐÚNG KỲ, CẢNH BÁO LỆCH KỲ & SHEET ĐỐI CHIẾU THEO KỲ ===")
    from period_filter import (
        PeriodFilter,
        filter_invoices_by_period,
        analyze_period_coverage,
        build_per_period_reconciliation,
        get_selectable_years,
    )
    import datetime

    # 0. Test danh sách năm 2010 -> năm hiện tại & phạm vi Từ kỳ -> Đến kỳ (Tháng / Quý / Năm)
    years = get_selectable_years()
    assert years[0] == 2010 and years[-1] == datetime.date.today().year

    pf_mr = PeriodFilter.for_month_range(2023, 11, 2024, 2)
    assert pf_mr.mode == "month_range"
    assert pf_mr.period_keys == ["11/2023", "12/2023", "01/2024", "02/2024"]
    assert pf_mr.contains_date(datetime.date(2023, 11, 1)) is True
    assert pf_mr.contains_date(datetime.date(2024, 2, 29)) is True
    assert pf_mr.contains_date(datetime.date(2024, 3, 1)) is False

    pf_qr = PeriodFilter.for_quarter_range(2023, 4, 2024, 2)
    assert pf_qr.mode == "quarter_range"
    assert pf_qr.period_keys == ["Q4/2023", "Q1/2024", "Q2/2024"]
    assert pf_qr.preferred_granularity() == "quarter"

    pf_yr = PeriodFilter.for_year_range(2010, 2012)
    assert pf_yr.mode == "year_range"
    assert pf_yr.period_keys == ["2010", "2011", "2012"]
    assert pf_yr.contains_date(datetime.date(2010, 1, 1)) is True
    assert pf_yr.contains_date(datetime.date(2012, 12, 31)) is True
    assert pf_yr.contains_date(datetime.date(2013, 1, 1)) is False

    pf_spec_qr = PeriodFilter.from_spec("Q1/2022..Q2/2023")
    assert pf_spec_qr.mode == "quarter_range" and len(pf_spec_qr.period_keys) == 6

    try:
        PeriodFilter.for_month_range(2024, 6, 2024, 3)
        assert False, "Phải báo lỗi khi kỳ bắt đầu lớn hơn kỳ kết thúc"
    except ValueError:
        pass

    tmp_dir = tempfile.mkdtemp(prefix="vat_test_period_")
    try:
        # 1. Tạo dữ liệu hóa đơn 2 quý (Q1/2024 & Q2/2024) và 1 HĐ ngày 28/03/2024 nhưng Nội bộ khai vào Q2/2024
        gdt_invoices = [
            {"ky_hieu": "1C24TAA", "so_hd": "101", "ngay_hd": "2024-01-15", "mst": "0100000001", "ten_doi_tac": "CTY GIA LAP A", "doanh_so": 10_000_000.0, "tien_thue": 1_000_000.0, "thue_suat_float": 0.10},
            {"ky_hieu": "1C24TAA", "so_hd": "102", "ngay_hd": "2024-04-20", "mst": "0100000002", "ten_doi_tac": "CTY GIA LAP B", "doanh_so": 20_000_000.0, "tien_thue": 2_000_000.0, "thue_suat_float": 0.10},
            {"ky_hieu": "1C24TAA", "so_hd": "103", "ngay_hd": "2024-07-10", "mst": "0100000003", "ten_doi_tac": "CTY GIA LAP C", "doanh_so": 30_000_000.0, "tien_thue": 3_000_000.0, "thue_suat_float": 0.10},
        ]
        nb_invoices = [
            {"ky_hieu": "1C24TAA", "so_hd": "101", "ngay_hd": "2024-01-15", "mst": "0100000001", "ten_doi_tac": "CTY GIA LAP A", "doanh_so": 10_000_000.0, "tien_thue": 1_000_000.0, "thue_suat_float": 0.10, "ky_ke_khai": "Q1/2024", "ky_ke_khai_explicit": True},
            {"ky_hieu": "1C24TAA", "so_hd": "102", "ngay_hd": "2024-04-20", "mst": "0100000002", "ten_doi_tac": "CTY GIA LAP B", "doanh_so": 20_000_000.0, "tien_thue": 2_000_000.0, "thue_suat_float": 0.10, "ky_ke_khai": "Q2/2024", "ky_ke_khai_explicit": True},
            # Hóa đơn ngày 28/03/2024 nhưng khai bổ sung vào Q2/2024 trên bảng kê nội bộ
            {"ky_hieu": "1C24TAA", "so_hd": "104", "ngay_hd": "2024-03-28", "mst": "0100000004", "ten_doi_tac": "CTY GIA LAP D", "doanh_so": 5_000_000.0, "tien_thue": 500_000.0, "thue_suat_float": 0.10, "ky_ke_khai": "Q2/2024", "ky_ke_khai_explicit": True},
        ]

        # Tạo 2 file XML 01/GTGT (Q1/2024 và Q2/2024)
        xml_q1 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu><HSoKhaiThue>
  <TTinChung><TTinTKhaiThue>
    <TKhaiThue><maTKhai>842</maTKhai><tenTKhai>Tờ khai thuế GTGT (01/GTGT)</tenTKhai>
      <KyKKhaiThue><kyKKhai>Q1/2024</kyKKhai></KyKKhaiThue><soLan>0</soLan><ngayLapTKhai>2024-04-25</ngayLapTKhai>
    </TKhaiThue>
    <NNT><mst>0100000099</mst><tenNNT>CONG TY GIA LAP TEST KY</tenNNT></NNT>
  </TTinTKhaiThue></TTinChung>
  <CTieuTKhaiChinh><ct23>10000000</ct23><ct24>1000000</ct24><ct25>1000000</ct25><ct34>0</ct34><ct35>0</ct35></CTieuTKhaiChinh>
</HSoKhaiThue></HSoThueDTu>"""
        xml_q2 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu><HSoKhaiThue>
  <TTinChung><TTinTKhaiThue>
    <TKhaiThue><maTKhai>842</maTKhai><tenTKhai>Tờ khai thuế GTGT (01/GTGT)</tenTKhai>
      <KyKKhaiThue><kyKKhai>Q2/2024</kyKKhai></KyKKhaiThue><soLan>0</soLan><ngayLapTKhai>2024-07-25</ngayLapTKhai>
    </TKhaiThue>
    <NNT><mst>0100000099</mst><tenNNT>CONG TY GIA LAP TEST KY</tenNNT></NNT>
  </TTinTKhaiThue></TTinChung>
  <CTieuTKhaiChinh><ct23>20000000</ct23><ct24>2000000</ct24><ct25>2000000</ct25><ct34>0</ct34><ct35>0</ct35></CTieuTKhaiChinh>
</HSoKhaiThue></HSoThueDTu>"""

        xml_dir = os.path.join(tmp_dir, "xmls")
        os.makedirs(xml_dir, exist_ok=True)
        with open(os.path.join(xml_dir, "01GTGT_Q1_2024.xml"), "w", encoding="utf-8") as f:
            f.write(xml_q1)
        with open(os.path.join(xml_dir, "01GTGT_Q2_2024.xml"), "w", encoding="utf-8") as f:
            f.write(xml_q2)

        # 2. Test quét độ phủ & phát hiện lệch kỳ (TCT có Q3/2024 mà NB/XML chỉ có Q1, Q2/2024)
        all_xml = TaxXmlParser.parse_multiple_vat_returns(xml_dir)
        cov = analyze_period_coverage(
            in_gdt=gdt_invoices,
            in_nb=nb_invoices,
            xml_periods_detail=all_xml["periods_detail"],
        )
        assert cov["granularity"] == "quarter"
        assert cov["common_periods"] == ["Q1/2024", "Q2/2024"]
        assert len(cov["mismatch_warnings"]) >= 1, "Phải cảnh báo khi TCT có thêm Q3/2024 không có trên Nội bộ"

        # 3. Test chọn đúng 1 kỳ Q2/2024 (lọc theo Ngày HĐ) -> khớp 100% giữa TCT, Nội bộ và XML Q2/2024
        pf_q2 = PeriodFilter.from_spec("Q2/2024")
        gdt_q2, st_g = filter_invoices_by_period(gdt_invoices, pf_q2, is_internal=False)
        nb_q2, st_n = filter_invoices_by_period(nb_invoices, pf_q2, is_internal=True)
        xml_q2_parsed = TaxXmlParser.parse_multiple_vat_returns(xml_dir, period_filter=pf_q2)
        assert len(gdt_q2) == 1 and gdt_q2[0]["so_hd"] == "102"
        assert st_g["excluded"] == 2
        assert len(nb_q2) == 1 and nb_q2[0]["so_hd"] == "102"
        assert xml_q2_parsed is not None and xml_q2_parsed["period_key"] == "Q2/2024"
        assert xml_q2_parsed["ct24"] == 2_000_000.0

        rec_q2 = VatReconciler.match_invoices(gdt_q2, nb_q2, match_type="Đầu vào")
        assert rec_q2["summary"]["matched_count"] == 1
        assert rec_q2["summary"]["only_in_gdt_count"] == 0
        assert rec_q2["summary"]["only_in_internal_count"] == 0
        ret_q2 = VatReconciler.reconcile_with_vat_return(nb_q2, [], xml_q2_parsed)
        assert ret_q2["is_perfect_match"] is True

        # 4. Test tùy chọn ưu tiên cột Kỳ kê khai trên Bảng kê Nội bộ -> HĐ 104 (ngày 28/03, khai Q2/2024) được tính vào Q2/2024
        pf_q2_decl = PeriodFilter.for_quarter(2024, 2, use_declared_period_for_internal=True)
        nb_q2_decl, _ = filter_invoices_by_period(nb_invoices, pf_q2_decl, is_internal=True)
        assert sorted(x["so_hd"] for x in nb_q2_decl) == ["102", "104"]

        # 5. Test chế độ match-xml (tự động khóa hóa đơn theo đúng các kỳ Q1, Q2 trên XML -> loại HĐ 103 ở Q3/2024)
        pf_match = PeriodFilter.from_spec("match-xml").resolve_with_xml_periods(all_xml["periods_detail"])
        gdt_m, _ = filter_invoices_by_period(gdt_invoices, pf_match, is_internal=False)
        assert sorted(x["so_hd"] for x in gdt_m) == ["101", "102"]

        # 6. Test cảnh báo chống so sánh chéo kỳ khi lọc Tháng 04/2024 với XML kỳ Quý Q2/2024
        warns_captured = []
        xml_m04 = TaxXmlParser.parse_multiple_vat_returns(
            xml_dir, period_filter=PeriodFilter.from_spec("04/2024"), log_fn=warns_captured.append
        )
        assert xml_m04 is None, "Không được gộp tờ khai Quý Q2/2024 khi người dùng chỉ lọc 1 tháng 04/2024"
        assert any("CẢNH BÁO LỆCH KỲ" in w for w in warns_captured)

        # 7. Test bảng Đối chiếu theo Kỳ & xuất Excel giữ nguyên sheet cũ + thêm sheet 'Đối chiếu theo Kỳ'
        per_rep = build_per_period_reconciliation(
            in_gdt=gdt_invoices[:2],
            in_nb=nb_invoices,  # Q1 có thêm HĐ 104 -> Q1 lệch, Q2 khớp 100%
            vat_return=all_xml,
            period_filter=pf_match,
        )
        assert per_rep is not None and len(per_rep["rows"]) == 2
        row_q1, row_q2 = per_rep["rows"][0], per_rep["rows"][1]
        assert row_q1["period_key"] == "Q1/2024" and row_q1["status"] != "Khớp đúng kỳ"
        assert row_q2["period_key"] == "Q2/2024" and row_q2["status"] == "Khớp đúng kỳ"

        out_xlsx = os.path.join(tmp_dir, "BaoCao_ChonKy.xlsx")
        ReconciliationReportExporter.export_report(
            out_xlsx,
            in_reconciliation=rec_q2,
            return_reconciliation=ret_q2,
            period_scope_label=pf_q2.label,
            per_period_report=per_rep,
            period_warnings=cov["mismatch_warnings"],
        )
        wb = openpyxl.load_workbook(out_xlsx, data_only=False)
        assert "Đối chiếu Tờ khai GTGT" in wb.sheetnames
        assert "Đối chiếu Đầu vào" in wb.sheetnames
        assert "Đối chiếu theo Kỳ" in wb.sheetnames
        ws_pp = wb["Đối chiếu theo Kỳ"]
        assert ws_pp.cell(5, 2).value == "Q1/2024"
        assert ws_pp.cell(6, 2).value == "Q2/2024"
        assert ws_pp.cell(6, 20).value == "Khớp đúng kỳ"
        assert str(ws_pp.cell(7, 4).value).startswith("=SUM(")
        assert "Phạm vi chọn kỳ" in str(wb["Đối chiếu Tờ khai GTGT"]["A2"].value)
        wb.close()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    print(">>> PASS: Chọn kỳ đối chiếu (Tháng/Quý/Năm/Khoảng ngày/Match XML/Cảnh báo lệch kỳ/Sheet theo kỳ) hoạt động chuẩn xác 100%.\n")


if __name__ == '__main__':
    test_excel_normalizer_multi_files_and_folders()
    test_xml_parser_single_and_folder()
    test_reconciler_and_export()
    test_mst_lookup_and_directory_export()
    test_mst_normalization_and_risk_formulas()
    test_output_rate_check_and_adj_37_38()
    test_vat_rate_auditor_and_export()
    test_taxpayer_status_directory_screening()
    test_ocr_worker_and_hddt_downloader()
    test_independent_main_mst_status_flow()
    test_period_selection_and_same_period_reconciliation()
    print("=================================================================")
    print(" TẤT CẢ 11 TEST CASES ĐỀU PASS 100%! HỆ THỐNG SẴN SÀNG SẢN XUẤT. ")
    print("=================================================================")
