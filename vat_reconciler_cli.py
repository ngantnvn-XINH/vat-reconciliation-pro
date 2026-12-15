# -*- coding: utf-8 -*-
"""
vat_reconciler_cli.py
---------------------
Giao diện dòng lệnh (CLI) tự động hóa:
1. Chế độ Đối chiếu GTGT:
   python vat_reconciler_cli.py --in-gdt <file/folder> --in-nb <file/folder> --out-gdt <file/folder> --out-nb <file/folder> --xml <file/folder_xml> --out <ket_qua.xlsx>
2. Chế độ Tra cứu Danh bạ Mã số thuế & Tình trạng hoạt động (Cục Thuế):
   python vat_reconciler_cli.py --mst-list "0100109106,0300588569" --mst-out DanhBa_MST.xlsx
   hoặc:
   python vat_reconciler_cli.py --mst-file <file_hoac_thu_muc_excel_chua_mst> --mst-out DanhBa_MST.xlsx
"""

import os
import sys
import argparse
from excel_normalizer import ExcelNormalizer
from xml_parser import TaxXmlParser
from reconciler import VatReconciler
from excel_exporter import ReconciliationReportExporter
from mst_lookup import MstLookupEngine
from vat_rate_auditor import audit_excel_sources
from taxpayer_status_checker import load_taxpayer_directory, screen_invoices_against_directory
from period_filter import (
    PeriodFilter,
    filter_invoices_by_period,
    analyze_period_coverage,
    build_per_period_reconciliation,
)


def main():
    parser = argparse.ArgumentParser(description="Phần mềm Đối chiếu Thuế GTGT Đa chiều & Tra cứu Danh bạ Mã số thuế (GDT)")
    parser.add_argument('--in-gdt', help="File hoặc Thư mục Excel HĐĐT Mua vào tải từ TCT", default=None)
    parser.add_argument('--in-nb', help="File hoặc Thư mục Excel Bảng kê Mua vào nội bộ kế toán", default=None)
    parser.add_argument('--out-gdt', help="File hoặc Thư mục Excel HĐĐT Bán ra tải từ TCT", default=None)
    parser.add_argument('--out-nb', help="File hoặc Thư mục Excel Bảng kê Bán ra nội bộ kế toán", default=None)
    parser.add_argument('--xml', help="File hoặc Thư mục XML Tờ khai thuế 01/GTGT (1 kỳ, cả kỳ hoàn hoặc nhiều năm)", default=None)
    parser.add_argument('--out', help="Đường dẫn file Excel kết quả đối chiếu", default="KetQua_DoiChieu_ThueGTGT.xlsx")

    parser.add_argument('--mst-list', help="Danh sách Mã số thuế cần tra cứu (ngăn cách bởi dấu phẩy hoặc khoảng trắng)", default=None)
    parser.add_argument('--mst-file', help="File hoặc Thư mục Excel/CSV chứa cột Mã số thuế cần trích xuất và tra cứu", default=None)
    parser.add_argument('--mst-out', help="Đường dẫn file Excel xuất Danh bạ Mã số thuế", default="DanhBa_MaSoThue_DoanhNghiep.xlsx")

    parser.add_argument('--rate-audit', help="File hoặc Thư mục Excel/CSV cần rà soát thuế suất GTGT (Sổ tay 2020-2026)", default=None)
    parser.add_argument('--rate-out', help="Đường dẫn file Excel xuất kết quả Sổ tay Kiểm tra Thuế suất GTGT", default="KetQua_RaSoat_ThueSuat_GTGT.xlsx")

    parser.add_argument('--nnt-dir', help="File hoặc Thư mục Danh bạ Trạng thái hoạt động NNT (Excel/CSV) để rà soát rủi ro hóa đơn", default=None)

    parser.add_argument(
        '--period',
        help="Chọn kỳ đối chiếu đúng trọng tâm (VD: '08/2024', 'Q3/2024', '2024', 'Q1/2024,Q2/2024', '01/2024..06/2024', 'match-xml')",
        default=None,
    )
    parser.add_argument('--from-date', help="Lọc từ ngày (DD/MM/YYYY hoặc YYYY-MM-DD)", default=None)
    parser.add_argument('--to-date', help="Lọc đến ngày (DD/MM/YYYY hoặc YYYY-MM-DD)", default=None)
    parser.add_argument(
        '--match-xml-periods',
        action='store_true',
        help="Tự động lọc hóa đơn/bảng kê khớp đúng các kỳ có trên Tờ khai XML 01/GTGT",
    )
    parser.add_argument(
        '--use-declared-period',
        action='store_true',
        help="Ưu tiên lọc Bảng kê Nội bộ theo cột Kỳ kê khai (nếu có) thay vì Ngày lập HĐ",
    )
    
    args = parser.parse_args()
    
    print("="*70)
    print("PHẦN MỀM ĐỐI CHIẾU THUẾ GTGT & TRA CỨU DANH BẠ MÃ SỐ THUẾ (v1.2)")
    print("="*70)

    # Nếu chạy chế độ Sổ tay Kiểm tra Thuế suất GTGT
    if args.rate_audit:
        print(f"[*] Bắt đầu Sổ tay Kiểm tra Thuế suất GTGT cho: {args.rate_audit}")
        rate_sources = [p.strip() for p in args.rate_audit.split(';') if p.strip()] if ';' in args.rate_audit else args.rate_audit
        rate_res = audit_excel_sources(rate_sources, log_fn=print)
        saved_rate = ReconciliationReportExporter.export_vat_rate_audit_report(rate_res, args.rate_out)
        print(f"\n>>> ĐÃ XUẤT FILE EXCEL RÀ SOÁT THUẾ SUẤT TẠI: {os.path.abspath(saved_rate)}")
        if not (args.in_gdt or args.in_nb or args.out_gdt or args.out_nb or args.xml or args.mst_list or args.mst_file):
            print("="*70)
            return

    # Nếu chạy chế độ tra cứu Danh bạ Mã số thuế
    if args.mst_list or args.mst_file:
        msts = []
        seen = set()
        if args.mst_list:
            for m in MstLookupEngine.extract_msts_from_text(args.mst_list):
                if m not in seen:
                    seen.add(m)
                    msts.append(m)
        if args.mst_file:
            for m in MstLookupEngine.extract_msts_from_files(args.mst_file):
                if m not in seen:
                    seen.add(m)
                    msts.append(m)

        if not msts:
            print("[!] Không tìm thấy Mã số thuế hợp lệ nào để tra cứu.")
            return

        print(f"[*] Bắt đầu tra cứu {len(msts):,} Mã số thuế từ dữ liệu đồng bộ Tổng cục Thuế...")
        results = MstLookupEngine.lookup_batch(
            msts,
            max_workers=6,
            progress_fn=lambda d, t, r: print(f"    [{d}/{t}] {r['mst']} -> {r['ten_nnt'] or 'Không tìm thấy'} | {r['tinh_trang']}")
        )
        saved_mst = MstLookupEngine.export_directory_to_excel(results, args.mst_out)
        print(f"\n>>> ĐÃ XUẤT FILE EXCEL DANH BẠ MÃ SỐ THUẾ TẠI: {os.path.abspath(saved_mst)}")
        if not (args.in_gdt or args.in_nb or args.out_gdt or args.out_nb or args.xml):
            print("="*70)
            return
    
    # Khởi tạo bộ lọc kỳ so sánh
    p_filter = PeriodFilter.from_spec(
        period_spec=args.period,
        from_date=args.from_date,
        to_date=args.to_date,
        match_xml_periods=args.match_xml_periods,
        use_declared_period_for_internal=args.use_declared_period,
    )
    if p_filter.is_active:
        print(f"[*] Phạm vi chọn kỳ đối chiếu: {p_filter.label}")

    in_gdt_list = []
    in_nb_list = []
    out_gdt_list = []
    out_nb_list = []
    vat_ret = None
    period_warnings = []

    if args.xml:
        print(f"[*] Đang phân tích hồ sơ XML tờ khai 01/GTGT: {args.xml}...")
        vat_ret = TaxXmlParser.parse_multiple_vat_returns(args.xml, log_fn=print, period_filter=p_filter)
        if vat_ret:
            print(f"    -> NNT: {vat_ret['ten_nnt']} | Kỳ/Giai đoạn: {vat_ret['ky_tinh_thue']} | Lần nộp: {vat_ret['lan_ke_khai']}")
            period_warnings.extend(vat_ret.get('filter_warnings') or [])
            if p_filter.mode == 'match_xml':
                p_filter = p_filter.resolve_with_xml_periods(vat_ret.get('periods_detail') or [])
                print(f"[*] Tự động khóa kỳ theo Tờ khai XML: {p_filter.label}")
        elif p_filter.mode == 'match_xml':
            print("[!] Không tìm thấy tờ khai XML 01/GTGT hợp lệ -> Chuyển về đối chiếu toàn bộ dữ liệu.")
            p_filter = PeriodFilter.all_periods()
    elif p_filter.mode == 'match_xml':
        print("[!] Chưa truyền --xml nên không thể lọc theo kỳ XML -> Chuyển về toàn bộ dữ liệu.")
        p_filter = PeriodFilter.all_periods()
    
    if args.in_gdt:
        print(f"[*] Đang chuẩn hóa HĐĐT Mua vào (TCT): {args.in_gdt}...")
        in_gdt_list = ExcelNormalizer.normalize_multiple_sources(args.in_gdt, deduplicate=True, invoice_side='in', log_fn=print)
        print(f"    -> Đã nạp & chuẩn hóa thành công: {len(in_gdt_list):,} hóa đơn")
        if p_filter.is_active:
            in_gdt_list, st = filter_invoices_by_period(in_gdt_list, p_filter, is_internal=False)
            print(f"    -> Lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ)")
        
    if args.in_nb:
        print(f"[*] Đang chuẩn hóa Bảng kê Mua vào (Nội bộ): {args.in_nb}...")
        in_nb_list = ExcelNormalizer.normalize_multiple_sources(args.in_nb, deduplicate=False, invoice_side='in', log_fn=print)
        print(f"    -> Đã nạp & chuẩn hóa thành công: {len(in_nb_list):,} hóa đơn")
        if p_filter.is_active:
            in_nb_list, st = filter_invoices_by_period(in_nb_list, p_filter, is_internal=True)
            print(f"    -> Lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ)")
        
    if args.out_gdt:
        print(f"[*] Đang chuẩn hóa HĐĐT Bán ra (TCT): {args.out_gdt}...")
        out_gdt_list = ExcelNormalizer.normalize_multiple_sources(args.out_gdt, deduplicate=True, invoice_side='out', log_fn=print)
        print(f"    -> Đã nạp & chuẩn hóa thành công: {len(out_gdt_list):,} hóa đơn")
        if p_filter.is_active:
            out_gdt_list, st = filter_invoices_by_period(out_gdt_list, p_filter, is_internal=False)
            print(f"    -> Lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ)")
        
    if args.out_nb:
        print(f"[*] Đang chuẩn hóa Bảng kê Bán ra (Nội bộ): {args.out_nb}...")
        out_nb_list = ExcelNormalizer.normalize_multiple_sources(args.out_nb, deduplicate=False, invoice_side='out', log_fn=print)
        print(f"    -> Đã nạp & chuẩn hóa thành công: {len(out_nb_list):,} hóa đơn")
        if p_filter.is_active:
            out_nb_list, st = filter_invoices_by_period(out_nb_list, p_filter, is_internal=True)
            print(f"    -> Lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ)")

    # Kiểm tra độ phủ & cảnh báo lệch kỳ giữa các nguồn sau khi lọc
    cov = analyze_period_coverage(
        in_gdt=in_gdt_list,
        in_nb=in_nb_list,
        out_gdt=out_gdt_list,
        out_nb=out_nb_list,
        xml_periods_detail=(vat_ret.get('periods_detail') or []) if vat_ret else [],
        use_declared_period_for_internal=p_filter.use_declared_period_for_internal,
    )
    for w in cov.get('mismatch_warnings') or []:
        if w not in period_warnings:
            period_warnings.append(w)
        print(f"[!] {w}")
        
    in_rec = None
    if in_gdt_list or in_nb_list:
        print("[*] Đang chạy thuật toán đối chiếu Đầu vào (TCT vs Nội bộ)...")
        in_rec = VatReconciler.match_invoices(in_gdt_list, in_nb_list, match_type="Đầu vào")
        s = in_rec['summary']
        print(f"    + Khớp 100%: {s['matched_count']:,} HĐ")
        print(f"    + Khớp HĐ nhưng lệch tiền: {s['diff_amount_count']:,} HĐ")
        print(f"    + Chỉ có trên TCT (bỏ sót): {s['only_in_gdt_count']:,} HĐ")
        print(f"    + Chỉ có ở Nội bộ (nghi vấn): {s['only_in_internal_count']:,} HĐ")
        
    out_rec = None
    if out_gdt_list or out_nb_list:
        print("[*] Đang chạy thuật toán đối chiếu Đầu ra (TCT vs Nội bộ)...")
        out_rec = VatReconciler.match_invoices(out_gdt_list, out_nb_list, match_type="Đầu ra")
        s = out_rec['summary']
        print(f"    + Khớp 100%: {s['matched_count']:,} HĐ")
        print(f"    + Khớp HĐ nhưng lệch tiền: {s['diff_amount_count']:,} HĐ")
        print(f"    + Chỉ có trên TCT: {s['only_in_gdt_count']:,} HĐ")
        print(f"    + Chỉ có ở Nội bộ: {s['only_in_internal_count']:,} HĐ")
        
    ret_rec = None
    if vat_ret:
        final_in = in_nb_list if in_nb_list else in_gdt_list
        final_out = out_nb_list if out_nb_list else out_gdt_list
        
        print("[*] Đang đối chiếu tổng hợp với các chỉ tiêu tờ khai 01/GTGT...")
        ret_rec = VatReconciler.reconcile_with_vat_return(final_in, final_out, vat_ret)
        for comp in ret_rec['comparisons']:
            diff_str = f"{comp['chenh_lech']:+,.0f}" if comp['chenh_lech'] != 0 else "0"
            print(f"    - Chỉ tiêu {comp['chi_tieu_ma']:5s} | HĐ: {comp['so_hoa_don']:>14,.0f} | Tờ khai: {comp['so_to_khai']:>14,.0f} | Lệch: {diff_str:>14s} | {comp['danh_gia']}")

    per_period_report = build_per_period_reconciliation(
        in_gdt=in_gdt_list,
        in_nb=in_nb_list,
        out_gdt=out_gdt_list,
        out_nb=out_nb_list,
        vat_return=vat_ret,
        period_filter=p_filter,
    )

    nnt_risk_report = None
    if args.nnt_dir:
        print(f"[*] Đang nạp Danh bạ Trạng thái hoạt động NNT: {args.nnt_dir}...")
        nnt_sources = [p.strip() for p in args.nnt_dir.split(';') if p.strip()] if ';' in args.nnt_dir else args.nnt_dir
        dir_map = load_taxpayer_directory(nnt_sources, log_fn=print)
        inv_sides = []
        final_in = in_nb_list if in_nb_list else in_gdt_list
        final_out = out_nb_list if out_nb_list else out_gdt_list
        if final_in:
            inv_sides.append(("Đầu vào", final_in))
        if final_out:
            inv_sides.append(("Đầu ra", final_out))
        if inv_sides and dir_map:
            nnt_risk_report = screen_invoices_against_directory(inv_sides, dir_map)
            tn = nnt_risk_report['totals']
            print(f"    -> Đã rà soát {tn['total_invoices']:,} HĐ: Rủi ro cao={tn['high_risk_count']:,} | Cảnh báo={tn['warn_count']:,} | Ngoài danh bạ={tn['missing_count']:,} | An toàn={tn['safe_count']:,}")
            
    print(f"[*] Đang xuất báo cáo Excel đối chiếu: {args.out}...")
    saved_file = ReconciliationReportExporter.export_report(
        args.out,
        in_rec,
        out_rec,
        ret_rec,
        nnt_risk_report=nnt_risk_report,
        period_scope_label=p_filter.label if p_filter.is_active else None,
        per_period_report=per_period_report,
        period_warnings=period_warnings or None,
    )
    print(f"\n>>> THÀNH CÔNG! Báo cáo đã lưu tại: {os.path.abspath(saved_file)}")
    print("="*70)

if __name__ == '__main__':
    main()
