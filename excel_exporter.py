# -*- coding: utf-8 -*-
"""
excel_exporter.py
-----------------
Module xuất báo cáo Excel đối chiếu thuế GTGT đa chiều:
1. Sheet 'Đối chiếu Tờ khai GTGT': So sánh chỉ tiêu [23], [24], [25], [26], [29], [30], [32], [34], [35] giữa Bảng kê và Tờ khai thuế (1 kỳ hoặc tổng hợp cả giai đoạn nhiều kỳ/nhiều năm).
2. Sheet 'Chi tiết Tờ khai theo Kỳ' (nếu chọn nhiều tờ khai XML / cả thư mục GTGT): Bảng kê chi tiết từng tờ khai hiệu lực cuối cùng của từng tháng/quý và dòng Tổng cộng toàn giai đoạn.
3. Sheet 'Đối chiếu Đầu vào': Danh sách khớp, lệch tiền, thừa bên TCT hoặc thừa bên Nội bộ.
4. Sheet 'Đối chiếu Đầu ra': Danh sách chi tiết hóa đơn đầu ra 2 bên.
"""

import os
from typing import Dict, Any, List, Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

class ReconciliationReportExporter:
    @staticmethod
    def export_report(
        output_path: str,
        in_reconciliation: Optional[Dict[str, Any]] = None,
        out_reconciliation: Optional[Dict[str, Any]] = None,
        return_reconciliation: Optional[Dict[str, Any]] = None,
        nnt_risk_report: Optional[Dict[str, Any]] = None,
        period_scope_label: Optional[str] = None,
        per_period_report: Optional[Dict[str, Any]] = None,
        period_warnings: Optional[List[str]] = None,
    ) -> str:
        wb = openpyxl.Workbook()
        default_sheet = wb.active
        
        # Style định dạng
        font_title = Font(name='Times New Roman', size=14, bold=True, color='1B365D')
        font_sub = Font(name='Times New Roman', size=11, italic=True)
        font_header = Font(name='Times New Roman', size=11, bold=True, color='FFFFFF')
        font_bold = Font(name='Times New Roman', size=11, bold=True)
        font_regular = Font(name='Times New Roman', size=11)
        font_alert = Font(name='Times New Roman', size=11, bold=True, color='9C0006')
        font_ok = Font(name='Times New Roman', size=11, bold=True, color='006100')
        
        fill_header = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        fill_section = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        fill_alert = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
        fill_ok = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
        fill_warn = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
        
        border_thin = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )
        
        align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        align_left = Alignment(horizontal='left', vertical='center')
        align_right = Alignment(horizontal='right', vertical='center')
        
        # ==========================================
        # 1. SHEET TỔNG HỢP ĐỐI CHIẾU TỜ KHAI THUẾ
        # ==========================================
        if return_reconciliation:
            ws_summary = wb.create_sheet(title='Đối chiếu Tờ khai GTGT')
            ws_summary.views.sheetView[0].showGridLines = True
            
            ws_summary.merge_cells('A1:G1')
            ws_summary['A1'] = "BẢNG ĐỐI CHIẾU TỔNG HỢP SỐ LIỆU HÓA ĐƠN VỚI TỜ KHAI THUẾ GTGT (01/GTGT)"
            ws_summary['A1'].font = font_title
            ws_summary['A1'].alignment = align_center
            
            ret_info = return_reconciliation.get('vat_return_info', {})
            ws_summary.merge_cells('A2:G2')
            scope_suffix = f" | Phạm vi chọn kỳ: {period_scope_label}" if period_scope_label else ""
            ws_summary['A2'] = f"Kỳ thuế: {ret_info.get('ky_tinh_thue', '')} - Lần nộp: {ret_info.get('lan_ke_khai', 0)} - NNT: {ret_info.get('ten_nnt', '')} (MST: {ret_info.get('ma_so_thue', '')}){scope_suffix}"
            ws_summary['A2'].font = font_sub
            ws_summary['A2'].alignment = align_center
            
            headers_ret = ['Mã chỉ tiêu', 'Tên chỉ tiêu tờ khai 01/GTGT', 'Phân loại', 'Số theo Hóa đơn / Bảng kê', 'Số kê khai trên Tờ khai', 'Chênh lệch (HĐ - Tờ khai)', 'Đánh giá trạng thái']
            for c_idx, h in enumerate(headers_ret, 1):
                cell = ws_summary.cell(4, c_idx, h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = align_center
                cell.border = border_thin
            ws_summary.row_dimensions[4].height = 28
            
            curr_row = 5
            for comp in return_reconciliation.get('comparisons', []):
                ws_summary.cell(curr_row, 1, comp['chi_tieu_ma']).alignment = align_center
                ws_summary.cell(curr_row, 2, comp['ten_chi_tieu']).alignment = align_left
                ws_summary.cell(curr_row, 3, comp['loai']).alignment = align_center
                
                c_hd = ws_summary.cell(curr_row, 4, comp['so_hoa_don'])
                c_hd.number_format = '#,##0'
                c_hd.alignment = align_right
                
                c_tk = ws_summary.cell(curr_row, 5, comp['so_to_khai'])
                c_tk.number_format = '#,##0'
                c_tk.alignment = align_right
                
                c_diff = ws_summary.cell(curr_row, 6, comp['chenh_lech'])
                c_diff.number_format = '#,##0'
                c_diff.alignment = align_right
                
                c_dg = ws_summary.cell(curr_row, 7, comp['danh_gia'])
                c_dg.alignment = align_center
                
                if comp['danh_gia'] == 'Khớp 100%':
                    c_dg.font = font_ok
                    c_dg.fill = fill_ok
                elif 'Lệch nhỏ' in comp['danh_gia'] or 'Có ĐC' in comp['danh_gia']:
                    c_dg.font = font_bold
                    c_dg.fill = fill_warn
                else:
                    c_dg.font = font_alert
                    c_dg.fill = fill_alert
                    c_diff.font = font_alert
                    
                for c in range(1, 8):
                    ws_summary.cell(curr_row, c).border = border_thin
                curr_row += 1

            # Kiểm tra nhân sai thuế suất bán ra & ảnh hưởng [37]/[38] ngay dưới bảng đối chiếu
            rate_chk = return_reconciliation.get('rate_check') or {}
            row_map_ret = {
                ws_summary.cell(r_i, 1).value: r_i
                for r_i in range(5, curr_row)
                if ws_summary.cell(r_i, 1).value
            }
            if '[30]' in row_map_ret and '[31]' in row_map_ret:
                r30, r31 = row_map_ret['[30]'], row_map_ret['[31]']
                ws_summary.cell(curr_row, 1, 'KT-TS5').alignment = align_center
                ws_summary.cell(curr_row, 2, 'Kiểm tra nhân sai thuế suất 5% bán ra ([31] vs [30]*5%)').alignment = align_left
                ws_summary.cell(curr_row, 3, 'Kiểm tra thuế suất').alignment = align_center
                c_exp5 = ws_summary.cell(curr_row, 4, f"=ROUND(E{r30}*0.05,0)")
                c_exp5.number_format = '#,##0'; c_exp5.alignment = align_right
                c_act5 = ws_summary.cell(curr_row, 5, f"=E{r31}")
                c_act5.number_format = '#,##0'; c_act5.alignment = align_right
                c_df5 = ws_summary.cell(curr_row, 6, f"=E{curr_row}-D{curr_row}")
                c_df5.number_format = '#,##0'; c_df5.alignment = align_right
                c_st5 = ws_summary.cell(curr_row, 7, f'=IF(ABS(F{curr_row})>1000,"SAI THUẾ SUẤT 5% - CẦN RÀ SOÁT","Khớp 100%")')
                c_st5.alignment = align_center
                if rate_chk.get('err_5_pct'):
                    c_st5.font = font_alert; c_st5.fill = fill_alert
                else:
                    c_st5.font = font_ok; c_st5.fill = fill_ok
                for c in range(1, 8):
                    ws_summary.cell(curr_row, c).border = border_thin
                curr_row += 1

            if '[32]' in row_map_ret and '[33]' in row_map_ret:
                r32, r33 = row_map_ret['[32]'], row_map_ret['[33]']
                ws_summary.cell(curr_row, 1, 'KT-TS10').alignment = align_center
                ws_summary.cell(curr_row, 2, 'Kiểm tra nhân sai thuế suất 8%/10% bán ra ([33] vs [32])').alignment = align_left
                ws_summary.cell(curr_row, 3, 'Kiểm tra thuế suất').alignment = align_center
                c_exp10 = ws_summary.cell(curr_row, 4, f"=ROUND(E{r32}*0.1,0)")
                c_exp10.number_format = '#,##0'; c_exp10.alignment = align_right
                c_act10 = ws_summary.cell(curr_row, 5, f"=E{r33}")
                c_act10.number_format = '#,##0'; c_act10.alignment = align_right
                c_df10 = ws_summary.cell(curr_row, 6, f"=E{curr_row}-D{curr_row}")
                c_df10.number_format = '#,##0'; c_df10.alignment = align_right
                c_st10 = ws_summary.cell(
                    curr_row, 7,
                    f'=IF(AND(E{r32}>0,OR(E{r33}<ROUND(E{r32}*0.08,0)-1000,E{r33}>ROUND(E{r32}*0.1,0)+1000)),"NGHI VẤN NHÂN SAI THUẾ SUẤT 8%/10%","Hợp lệ (8%-10%)")'
                )
                c_st10.alignment = align_center
                if rate_chk.get('err_10_pct'):
                    c_st10.font = font_alert; c_st10.fill = fill_alert
                else:
                    c_st10.font = font_ok; c_st10.fill = fill_ok
                for c in range(1, 8):
                    ws_summary.cell(curr_row, c).border = border_thin
                curr_row += 1

            if '[37]' in row_map_ret and '[38]' in row_map_ret:
                r37, r38 = row_map_ret['[37]'], row_map_ret['[38]']
                ws_summary.cell(curr_row, 1, '[38]-[37]').alignment = align_center
                ws_summary.cell(curr_row, 2, 'Ảnh hưởng thuần điều chỉnh các kỳ trước ([38] - [37])').alignment = align_left
                ws_summary.cell(curr_row, 3, 'Điều chỉnh kỳ trước').alignment = align_center
                ws_summary.cell(curr_row, 4, 0).number_format = '#,##0'
                c_net = ws_summary.cell(curr_row, 5, f"=E{r38}-E{r37}")
                c_net.number_format = '#,##0'; c_net.alignment = align_right
                c_ndf = ws_summary.cell(curr_row, 6, f"=E{curr_row}")
                c_ndf.number_format = '#,##0'; c_ndf.alignment = align_right
                inv_err_cnt = int(rate_chk.get('output_rate_error_count', 0) or 0)
                note_msg = (
                    f"Phát hiện {inv_err_cnt} HĐ bán ra lệch tiền thuế"
                    if inv_err_cnt > 0
                    else '=IF(E' + str(curr_row) + '<>0,"Có biến động ĐC [37]/[38]","Không phát sinh ĐC")'
                )
                c_nst = ws_summary.cell(curr_row, 7, note_msg)
                c_nst.alignment = align_center
                if inv_err_cnt > 0 or abs(rate_chk.get('net_adj_38_37', 0)) > 0:
                    c_nst.font = font_bold; c_nst.fill = fill_warn
                else:
                    c_nst.font = font_ok; c_nst.fill = fill_ok
                for c in range(1, 8):
                    ws_summary.cell(curr_row, c).border = border_thin
                curr_row += 1
                
            ws_summary.freeze_panes = 'A5'

            # ==========================================
            # 1B. SHEET CHI TIẾT TỜ KHAI 01/GTGT THEO TỪNG KỲ (NẾU NHIỀU KỲ)
            # ==========================================
            periods_detail = ret_info.get('periods_detail', [])
            if len(periods_detail) > 1:
                ws_per = wb.create_sheet(title='Chi tiết Tờ khai theo Kỳ')
                ws_per.views.sheetView[0].showGridLines = True

                ws_per.merge_cells('A1:P1')
                ws_per['A1'] = "BẢNG TỔNG HỢP TỜ KHAI 01/GTGT HIỆU LỰC CUỐI CÙNG THEO TỪNG KỲ TÍNH THUẾ"
                ws_per['A1'].font = font_title
                ws_per['A1'].alignment = align_center

                ws_per.merge_cells('A2:P2')
                ws_per['A2'] = f"NNT: {ret_info.get('ten_nnt', '')} (MST: {ret_info.get('ma_so_thue', '')}) | Giai đoạn: {ret_info.get('ky_tinh_thue', '')}"
                ws_per['A2'].font = font_sub
                ws_per['A2'].alignment = align_center

                per_headers = [
                    'STT', 'Kỳ tính thuế', 'Lần bổ sung', 'Ngày nộp', 'Tên file XML',
                    '[22] Khấu trừ kỳ trước', '[23] GT mua vào', '[24] Thuế mua vào', '[25] Thuế được khấu trừ',
                    '[26] Bán ra KCT', '[29] Bán ra 0%', '[30] Bán ra 5%', '[31] Thuế 5%',
                    '[32] Bán ra 10%/8%', '[33] Thuế 10%/8%', '[34] Tổng DT bán ra', '[35] Tổng thuế bán ra',
                    '[40] Thuế phải nộp', '[43] Khấu trừ chuyển kỳ sau',
                    '[37] ĐC giảm kỳ trước', '[38] ĐC tăng kỳ trước',
                    'Ảnh hưởng ĐC\n([38]-[37])', 'Chênh lệch\n[31]-[30]*5%',
                    'Cảnh báo Thuế suất & [37]/[38]'
                ]
                for c_idx, h in enumerate(per_headers, 1):
                    cell = ws_per.cell(4, c_idx, h)
                    cell.font = font_header
                    cell.fill = fill_header
                    cell.alignment = align_center
                    cell.border = border_thin
                ws_per.row_dimensions[4].height = 28

                p_row = 5
                ct_cols = ['ct22', 'ct23', 'ct24', 'ct25', 'ct26', 'ct29', 'ct30', 'ct31', 'ct32', 'ct33', 'ct34', 'ct35', 'ct40', 'ct43']
                for idx, p in enumerate(periods_detail, 1):
                    ws_per.cell(p_row, 1, idx).alignment = align_center
                    ws_per.cell(p_row, 2, p.get('period_key') or p.get('ky_tinh_thue', '')).alignment = align_center
                    lan = int(p.get('lan_ke_khai', 0))
                    lan_txt = "Lần đầu" if lan == 0 else f"BS lần {lan}"
                    ws_per.cell(p_row, 3, lan_txt).alignment = align_center
                    ws_per.cell(p_row, 4, p.get('ngay_nop', '')).alignment = align_center
                    ws_per.cell(p_row, 5, p.get('file_name', '')).alignment = align_left

                    for offset, ck in enumerate(ct_cols):
                        c_val = ws_per.cell(p_row, 6 + offset, float(p.get(ck, 0.0)))
                        c_val.number_format = '#,##0'
                        c_val.alignment = align_right

                    # T..X (cols 20..24): [37], [38], Ảnh hưởng ĐC ([38]-[37]), Chênh lệch [31]-[30]*5%, Cảnh báo
                    c37 = ws_per.cell(p_row, 20, float(p.get('ct37', 0.0)))
                    c37.number_format = '#,##0'; c37.alignment = align_right
                    c38 = ws_per.cell(p_row, 21, float(p.get('ct38', 0.0)))
                    c38.number_format = '#,##0'; c38.alignment = align_right
                    c_net = ws_per.cell(p_row, 22, f"=U{p_row}-T{p_row}")
                    c_net.number_format = '#,##0'; c_net.alignment = align_right
                    c_ts5 = ws_per.cell(p_row, 23, f"=M{p_row}-ROUND(L{p_row}*0.05,0)")
                    c_ts5.number_format = '#,##0'; c_ts5.alignment = align_right
                    c_msg = ws_per.cell(
                        p_row, 24,
                        f'=IF(ABS(W{p_row})>1000,"SAI THUẾ SUẤT 5% ([31] vs [30]*5%)",'
                        f'IF(AND(N{p_row}>0,OR(O{p_row}<ROUND(N{p_row}*0.08,0)-1000,O{p_row}>ROUND(N{p_row}*0.1,0)+1000)),'
                        f'"NGHI VẤN THUẾ SUẤT 8%/10% ([33] vs [32])",'
                        f'IF(OR(T{p_row}>0,U{p_row}>0),"CÓ ĐC [37]/[38] - KIỂM TRA KHBS","OK")))'
                    )
                    c_msg.alignment = align_left

                    for c in range(1, len(per_headers) + 1):
                        ws_per.cell(p_row, c).border = border_thin
                    p_row += 1

                # Dòng Tổng cộng toàn giai đoạn
                ws_per.merge_cells(start_row=p_row, start_column=1, end_row=p_row, end_column=5)
                c_tot_lbl = ws_per.cell(p_row, 1, f"TỔNG CỘNG ({len(periods_detail)} KỲ)")
                c_tot_lbl.font = font_bold
                c_tot_lbl.alignment = align_center

                for offset, ck in enumerate(ct_cols):
                    col_idx = 6 + offset
                    col_let = get_column_letter(col_idx)
                    if ck == 'ct22':
                        val = float(periods_detail[0].get('ct22', 0.0))
                    elif ck == 'ct43':
                        val = float(periods_detail[-1].get('ct43', 0.0))
                    else:
                        val = f"=SUM({col_let}5:{col_let}{p_row - 1})"
                    c_sum = ws_per.cell(p_row, col_idx, val)
                    c_sum.font = font_bold
                    c_sum.number_format = '#,##0'
                    c_sum.alignment = align_right

                for col_idx in (20, 21, 22, 23):
                    col_let = get_column_letter(col_idx)
                    c_sum = ws_per.cell(p_row, col_idx, f"=SUM({col_let}5:{col_let}{p_row - 1})")
                    c_sum.font = font_bold
                    c_sum.number_format = '#,##0'
                    c_sum.alignment = align_right
                c_cnt_err = ws_per.cell(p_row, 24, f'=COUNTIF(X5:X{p_row - 1},"<>OK")&" kỳ có cảnh báo"')
                c_cnt_err.font = font_bold
                c_cnt_err.alignment = align_center

                for c in range(1, len(per_headers) + 1):
                    cell = ws_per.cell(p_row, c)
                    cell.fill = fill_section
                    cell.border = border_thin

                ws_per.freeze_panes = 'A5'
            
        # ==========================================
        # 2. SHEET ĐỐI CHIẾU ĐẦU VÀO & ĐẦU RA (GDT vs NỘI BỘ)
        # ==========================================
        def create_match_sheet(sheet_title, rec_data):
            if not rec_data:
                return
            ws = wb.create_sheet(title=sheet_title)
            ws.views.sheetView[0].showGridLines = True
            
            ws.merge_cells('A1:O1')
            ws['A1'] = f"KẾT QUẢ ĐỐI CHIẾU HÓA ĐƠN {rec_data.get('match_type', '').upper()} GIỮA HỆ THỐNG TCT (HĐĐT) VÀ BẢNG KÊ NỘI BỘ"
            ws['A1'].font = font_title
            ws['A1'].alignment = align_center
            
            sum_info = rec_data.get('summary', {})
            ws.merge_cells('A2:O2')
            scope_prefix = f"[Kỳ: {period_scope_label}]  " if period_scope_label else ""
            ws['A2'] = (f"{scope_prefix}Tổng HĐ TCT: {sum_info.get('total_gdt_count',0):,} (DS: {sum_info.get('total_gdt_doanh_so',0):,.0f} | Thuế: {sum_info.get('total_gdt_tien_thue',0):,.0f})  ---  "
                        f"Tổng HĐ Nội bộ: {sum_info.get('total_internal_count',0):,} (DS: {sum_info.get('total_internal_doanh_so',0):,.0f} | Thuế: {sum_info.get('total_internal_tien_thue',0):,.0f})")
            ws['A2'].font = font_sub
            ws['A2'].alignment = align_center
            
            headers = [
                'STT', 'Trạng thái đối chiếu', 'Số HĐ (TCT)', 'Ký hiệu (TCT)', 'Ngày HĐ (TCT)', 'MST',
                'Doanh số (TCT)', 'Tiền thuế (TCT)', 'Số HĐ (Nội bộ)', 'Ngày HĐ (Nội bộ)', 
                'Doanh số (Nội bộ)', 'Tiền thuế (Nội bộ)', 'Lệch Doanh số', 'Lệch Tiền thuế', 'Diễn giải / Ghi chú'
            ]
            for c_idx, h in enumerate(headers, 1):
                cell = ws.cell(4, c_idx, h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = align_center
                cell.border = border_thin
            ws.row_dimensions[4].height = 26
            
            r_idx = 5
            stt = 1
            for item in rec_data.get('matched_perfect', []):
                ws.cell(r_idx, 1, stt).alignment = align_center
                c_st = ws.cell(r_idx, 2, item['trang_thai'])
                c_st.alignment = align_center; c_st.font = font_ok; c_st.fill = fill_ok
                
                ws.cell(r_idx, 3, item['so_hd_gdt']).alignment = align_center
                ws.cell(r_idx, 4, item['ky_hieu_gdt']).alignment = align_center
                ws.cell(r_idx, 5, item['ngay_hd_gdt']).alignment = align_center
                ws.cell(r_idx, 6, item['mst_gdt']).alignment = align_center
                
                c_ds1 = ws.cell(r_idx, 7, item['doanh_so_gdt']); c_ds1.number_format = '#,##0'; c_ds1.alignment = align_right
                c_th1 = ws.cell(r_idx, 8, item['tien_thue_gdt']); c_th1.number_format = '#,##0'; c_th1.alignment = align_right
                
                ws.cell(r_idx, 9, item['so_hd_nb']).alignment = align_center
                ws.cell(r_idx, 10, item['ngay_hd_nb']).alignment = align_center
                c_ds2 = ws.cell(r_idx, 11, item['doanh_so_nb']); c_ds2.number_format = '#,##0'; c_ds2.alignment = align_right
                c_th2 = ws.cell(r_idx, 12, item['tien_thue_nb']); c_th2.number_format = '#,##0'; c_th2.alignment = align_right
                
                c_df1 = ws.cell(r_idx, 13, item['diff_doanh_so']); c_df1.number_format = '#,##0'; c_df1.alignment = align_right
                c_df2 = ws.cell(r_idx, 14, item['diff_tien_thue']); c_df2.number_format = '#,##0'; c_df2.alignment = align_right
                ws.cell(r_idx, 15, item['dien_giai']).alignment = align_left
                
                for c in range(1, 16): ws.cell(r_idx, c).border = border_thin
                r_idx += 1; stt += 1
                
            for item in rec_data.get('matched_diff_amount', []):
                ws.cell(r_idx, 1, stt).alignment = align_center
                c_st = ws.cell(r_idx, 2, item['trang_thai'])
                c_st.alignment = align_center; c_st.font = font_alert; c_st.fill = fill_alert
                
                ws.cell(r_idx, 3, item['so_hd_gdt']).alignment = align_center
                ws.cell(r_idx, 4, item['ky_hieu_gdt']).alignment = align_center
                ws.cell(r_idx, 5, item['ngay_hd_gdt']).alignment = align_center
                ws.cell(r_idx, 6, item['mst_gdt']).alignment = align_center
                
                c_ds1 = ws.cell(r_idx, 7, item['doanh_so_gdt']); c_ds1.number_format = '#,##0'; c_ds1.alignment = align_right
                c_th1 = ws.cell(r_idx, 8, item['tien_thue_gdt']); c_th1.number_format = '#,##0'; c_th1.alignment = align_right
                
                ws.cell(r_idx, 9, item['so_hd_nb']).alignment = align_center
                ws.cell(r_idx, 10, item['ngay_hd_nb']).alignment = align_center
                c_ds2 = ws.cell(r_idx, 11, item['doanh_so_nb']); c_ds2.number_format = '#,##0'; c_ds2.alignment = align_right
                c_th2 = ws.cell(r_idx, 12, item['tien_thue_nb']); c_th2.number_format = '#,##0'; c_th2.alignment = align_right
                
                c_df1 = ws.cell(r_idx, 13, item['diff_doanh_so']); c_df1.number_format = '#,##0'; c_df1.alignment = align_right; c_df1.font = font_alert
                c_df2 = ws.cell(r_idx, 14, item['diff_tien_thue']); c_df2.number_format = '#,##0'; c_df2.alignment = align_right; c_df2.font = font_alert
                ws.cell(r_idx, 15, item['dien_giai']).alignment = align_left
                
                for c in range(1, 16): ws.cell(r_idx, c).border = border_thin
                r_idx += 1; stt += 1
                
            for item in rec_data.get('only_in_gdt', []):
                ws.cell(r_idx, 1, stt).alignment = align_center
                c_st = ws.cell(r_idx, 2, 'Chỉ có trên TCT (Bỏ sót)')
                c_st.alignment = align_center; c_st.font = font_alert; c_st.fill = fill_warn
                
                ws.cell(r_idx, 3, item.get('so_hd', '')).alignment = align_center
                ws.cell(r_idx, 4, item.get('ky_hieu', '')).alignment = align_center
                ws.cell(r_idx, 5, item.get('ngay_hd', '')).alignment = align_center
                ws.cell(r_idx, 6, item.get('mst', '')).alignment = align_center
                
                c_ds1 = ws.cell(r_idx, 7, item.get('doanh_so', 0)); c_ds1.number_format = '#,##0'; c_ds1.alignment = align_right
                c_th1 = ws.cell(r_idx, 8, item.get('tien_thue', 0)); c_th1.number_format = '#,##0'; c_th1.alignment = align_right
                
                ws.cell(r_idx, 9, '-').alignment = align_center
                ws.cell(r_idx, 10, '-').alignment = align_center
                ws.cell(r_idx, 11, 0).number_format = '#,##0'
                ws.cell(r_idx, 12, 0).number_format = '#,##0'
                
                c_df1 = ws.cell(r_idx, 13, item.get('doanh_so', 0)); c_df1.number_format = '#,##0'; c_df1.alignment = align_right; c_df1.font = font_alert
                c_df2 = ws.cell(r_idx, 14, item.get('tien_thue', 0)); c_df2.number_format = '#,##0'; c_df2.alignment = align_right; c_df2.font = font_alert
                ws.cell(r_idx, 15, item.get('dien_giai', '')).alignment = align_left
                
                for c in range(1, 16): ws.cell(r_idx, c).border = border_thin
                r_idx += 1; stt += 1
                
            for item in rec_data.get('only_in_internal', []):
                ws.cell(r_idx, 1, stt).alignment = align_center
                c_st = ws.cell(r_idx, 2, 'Chỉ có ở Nội bộ (Không có trên TCT)')
                c_st.alignment = align_center; c_st.font = font_alert; c_st.fill = fill_alert
                
                ws.cell(r_idx, 3, '-').alignment = align_center
                ws.cell(r_idx, 4, '-').alignment = align_center
                ws.cell(r_idx, 5, '-').alignment = align_center
                ws.cell(r_idx, 6, item.get('mst', '')).alignment = align_center
                ws.cell(r_idx, 7, 0).number_format = '#,##0'
                ws.cell(r_idx, 8, 0).number_format = '#,##0'
                
                ws.cell(r_idx, 9, item.get('so_hd', '')).alignment = align_center
                ws.cell(r_idx, 10, item.get('ngay_hd', '')).alignment = align_center
                c_ds2 = ws.cell(r_idx, 11, item.get('doanh_so', 0)); c_ds2.number_format = '#,##0'; c_ds2.alignment = align_right
                c_th2 = ws.cell(r_idx, 12, item.get('tien_thue', 0)); c_th2.number_format = '#,##0'; c_th2.alignment = align_right
                
                c_df1 = ws.cell(r_idx, 13, -item.get('doanh_so', 0)); c_df1.number_format = '#,##0'; c_df1.alignment = align_right; c_df1.font = font_alert
                c_df2 = ws.cell(r_idx, 14, -item.get('tien_thue', 0)); c_df2.number_format = '#,##0'; c_df2.alignment = align_right; c_df2.font = font_alert
                ws.cell(r_idx, 15, item.get('dien_giai', '')).alignment = align_left
                
                for c in range(1, 16): ws.cell(r_idx, c).border = border_thin
                r_idx += 1; stt += 1
                
            ws.freeze_panes = 'A5'
            
        create_match_sheet('Đối chiếu Đầu vào', in_reconciliation)
        create_match_sheet('Đối chiếu Đầu ra', out_reconciliation)

        # ==========================================
        # 3. SHEET RỦI RO TRÙNG HĐ & TTNH (CÔNG THỨC ĐỘNG)
        # ==========================================
        in_risk = (in_reconciliation or {}).get('risk_analysis') or {}
        flagged_risks = in_risk.get('flagged_rows') or []
        if flagged_risks:
            ws_risk = wb.create_sheet(title='Rủi ro Trùng HĐ & TTNH')
            ws_risk.views.sheetView[0].showGridLines = True

            ws_risk.merge_cells('A1:N1')
            ws_risk['A1'] = "RÀ SOÁT HÓA ĐƠN ĐẦU VÀO: TRÙNG 4 ĐIỀU KIỆN & TỔNG CÙNG NGÀY >= NGƯỠNG TTNH (20TR / 5TR TỪ 01/07/2025)"
            ws_risk['A1'].font = font_title
            ws_risk['A1'].alignment = align_center

            ws_risk.merge_cells('A2:N2')
            ws_risk['A2'] = (
                f"Phát hiện trùng 4ĐK: {in_risk.get('duplicate_count', 0):,} dòng  |  "
                f"Tổng cùng ngày >= ngưỡng TTNH: {in_risk.get('over_threshold_count', 0):,} dòng  |  "
                f"Trong đó chia nhỏ HĐ cùng ngày: {in_risk.get('split_same_day_count', 0):,} dòng"
            )
            ws_risk['A2'].font = font_sub
            ws_risk['A2'].alignment = align_center

            r_headers = [
                'STT', 'Nguồn', 'Số HĐ', 'Ký hiệu', 'Ngày HĐ', 'MST Người bán', 'Tên Người bán',
                'Doanh số chưa thuế', 'Tiền thuế GTGT', 'Tổng thanh toán',
                'Số lần trùng\n(COUNTIFS 4ĐK)', 'Tổng cùng ngày\n(SUMIFS NCC+Ngày)',
                'Ngưỡng TTNH\n(20tr / 5tr)', 'Cảnh báo rủi ro (Công thức động)'
            ]
            for c_idx, h in enumerate(r_headers, 1):
                cell = ws_risk.cell(4, c_idx, h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = align_center
                cell.border = border_thin
            ws_risk.row_dimensions[4].height = 28

            last_r = 4 + len(flagged_risks)
            for idx_r, item in enumerate(flagged_risks, start=1):
                rr = 4 + idx_r
                ws_risk.cell(rr, 1, idx_r).alignment = align_center
                ws_risk.cell(rr, 2, item.get('nguon', '')).alignment = align_center
                c_so = ws_risk.cell(rr, 3, item.get('so_hd', ''))
                c_so.alignment = align_center
                c_so.number_format = '@'
                ws_risk.cell(rr, 4, item.get('ky_hieu', '')).alignment = align_center
                ws_risk.cell(rr, 5, item.get('ngay_hd', '')).alignment = align_center
                c_mst = ws_risk.cell(rr, 6, item.get('mst', ''))
                c_mst.alignment = align_center
                c_mst.number_format = '@'
                ws_risk.cell(rr, 7, item.get('ten_doi_tac', '')).alignment = align_left

                c_ds = ws_risk.cell(rr, 8, item.get('doanh_so', 0))
                c_ds.number_format = '#,##0'; c_ds.alignment = align_right
                c_th = ws_risk.cell(rr, 9, item.get('tien_thue', 0))
                c_th.number_format = '#,##0'; c_th.alignment = align_right
                c_tt = ws_risk.cell(rr, 10, f"=H{rr}+I{rr}")
                c_tt.number_format = '#,##0'; c_tt.alignment = align_right

                c_dup = ws_risk.cell(
                    rr, 11,
                    f"=COUNTIFS($C$5:$C${last_r},C{rr},$E$5:$E${last_r},E{rr},$F$5:$F${last_r},F{rr},$H$5:$H${last_r},H{rr})"
                )
                c_dup.number_format = '#,##0'; c_dup.alignment = align_center

                c_day = ws_risk.cell(
                    rr, 12,
                    f"=SUMIFS($J$5:$J${last_r},$E$5:$E${last_r},E{rr},$F$5:$F${last_r},F{rr})"
                )
                c_day.number_format = '#,##0'; c_day.alignment = align_right

                c_thr = ws_risk.cell(rr, 13, item.get('nguong_ttnh', 20_000_000))
                c_thr.number_format = '#,##0'; c_thr.alignment = align_right

                c_warn = ws_risk.cell(
                    rr, 14,
                    f'=IF(AND(K{rr}>1,L{rr}>=M{rr}),"TRÙNG HĐ 4ĐK & VƯỢT NGƯỠNG TTNH",'
                    f'IF(K{rr}>1,"TRÙNG HÓA ĐƠN (4ĐK)",'
                    f'IF(AND(J{rr}<M{rr},L{rr}>=M{rr}),"CHIA NHỎ HĐ CÙNG NGÀY (>= NGƯỠNG TTNH)",'
                    f'IF(L{rr}>=M{rr},"BẮT BUỘC TT QUA NGÂN HÀNG","Hợp lệ"))))'
                )
                c_warn.alignment = align_left
                if item.get('so_lan_trung', 1) > 1:
                    c_warn.font = font_alert; c_warn.fill = fill_alert
                else:
                    c_warn.font = font_bold; c_warn.fill = fill_warn

                for c in range(1, 15):
                    ws_risk.cell(rr, c).border = border_thin

            ws_risk.freeze_panes = 'A5'

        # ==========================================
        # 5. SHEET RÀ SOÁT RỦI RO TRẠNG THÁI HOẠT ĐỘNG NNT (NẾU CÓ DANH BẠ NNT)
        # ==========================================
        if nnt_risk_report:
            ws_nnt = wb.create_sheet(title='Rủi ro Trạng thái NNT')
            ws_nnt.views.sheetView[0].showGridLines = True

            tot_nnt = nnt_risk_report.get('totals', {})
            ws_nnt.cell(1, 1, "BÁO CÁO RÀ SOÁT RỦI RO HÓA ĐƠN THEO DANH BẠ TRẠNG THÁI NGƯỜI NỘP THUẾ").font = font_title
            ws_nnt.cell(
                2, 1,
                f"Đã đối chiếu {tot_nnt.get('total_invoices', 0):,} HĐ với {nnt_risk_report.get('directory_count', 0):,} MST trong danh bạ | "
                f"Rủi ro cao: {tot_nnt.get('high_risk_count', 0):,} HĐ | "
                f"Cảnh báo: {tot_nnt.get('warn_count', 0):,} HĐ | "
                f"Ngoài danh bạ/Thiếu MST: {tot_nnt.get('missing_count', 0):,} HĐ | "
                f"An toàn: {tot_nnt.get('safe_count', 0):,} HĐ"
            ).font = font_sub

            # Bảng 1: Tổng hợp theo MST
            ws_nnt.cell(4, 1, "1. TỔNG HỢP THEO MÃ SỐ THUẾ CÓ RỦI RO / CẢNH BÁO").font = font_bold
            hdr_mst = [
                "STT", "Loại HĐ", "Mã số thuế", "Tên NNT / Đối tác",
                "Tình trạng hoạt động (Danh bạ)", "Ngày ngừng/thay đổi",
                "Số lượng HĐ", "Tổng doanh số", "Tổng tiền thuế", "Đánh giá rủi ro"
            ]
            for c, h in enumerate(hdr_mst, 1):
                cell = ws_nnt.cell(5, c, h)
                cell.font = font_header; cell.fill = fill_header
                cell.alignment = align_center; cell.border = border_thin
            ws_nnt.row_dimensions[5].height = 28

            mst_sum = nnt_risk_report.get('mst_summary', [])
            rr = 6
            if not mst_sum:
                ws_nnt.cell(rr, 1, "100% hóa đơn có MST đang hoạt động an toàn theo Danh bạ NNT cung cấp.").font = font_ok
                rr += 2
            else:
                for idx, item in enumerate(mst_sum, 1):
                    vals = [
                        idx, item.get('loai_hd', ''), item.get('mst', ''), item.get('ten_nnt', ''),
                        item.get('tinh_trang_nnt', ''), item.get('ngay_thay_doi_nnt', ''),
                        item.get('so_luong_hd', 0), item.get('tong_doanh_so', 0.0),
                        item.get('tong_tien_thue', 0.0), item.get('ket_qua_rui_ro', ''),
                    ]
                    r_text = str(item.get('ket_qua_rui_ro', ''))
                    for c, val in enumerate(vals, 1):
                        cell = ws_nnt.cell(rr, c, val)
                        cell.border = border_thin; cell.font = font_regular
                        if c in (1, 2, 3, 6):
                            cell.alignment = align_center
                        elif c in (7, 8, 9):
                            cell.alignment = align_right; cell.number_format = '#,##0'
                        else:
                            cell.alignment = align_left
                        if c == 10:
                            if 'RỦI RO' in r_text:
                                cell.font = font_alert; cell.fill = fill_alert
                            else:
                                cell.font = font_bold; cell.fill = fill_warn
                    rr += 1
                rr += 1

            # Bảng 2: Chi tiết từng hóa đơn có rủi ro / cảnh báo
            flagged = nnt_risk_report.get('flagged_rows', [])
            ws_nnt.cell(rr, 1, "2. CHI TIẾT TỪNG HÓA ĐƠN RỦI RO / CẦN KIỂM TRA THEO DANH BẠ NNT").font = font_bold
            rr += 1
            hdr_det = [
                "STT", "Loại HĐ", "Số HĐ", "Ký hiệu", "Ngày HĐ", "Mã số thuế",
                "Tên đối tác trên HĐ", "Tên NNT trên Danh bạ", "Tình trạng hoạt động",
                "Ngày ngừng/thay đổi", "Tiền hàng", "Tiền thuế", "Kết quả rà soát rủi ro"
            ]
            for c, h in enumerate(hdr_det, 1):
                cell = ws_nnt.cell(rr, c, h)
                cell.font = font_header; cell.fill = fill_header
                cell.alignment = align_center; cell.border = border_thin
            ws_nnt.row_dimensions[rr].height = 28
            rr += 1

            for idx, item in enumerate(flagged, 1):
                vals = [
                    idx, item.get('loai_hd', ''), item.get('so_hd', ''), item.get('ky_hieu', ''),
                    item.get('ngay_hd', ''), item.get('mst', ''), item.get('ten_doi_tac_hd', ''),
                    item.get('ten_nnt_danh_ba', ''), item.get('tinh_trang_nnt', ''),
                    item.get('ngay_thay_doi_nnt', ''), item.get('doanh_so', 0.0),
                    item.get('tien_thue', 0.0), item.get('ket_qua_rui_ro', ''),
                ]
                r_text = str(item.get('ket_qua_rui_ro', ''))
                for c, val in enumerate(vals, 1):
                    cell = ws_nnt.cell(rr, c, val)
                    cell.border = border_thin; cell.font = font_regular
                    if c in (1, 2, 3, 4, 5, 6, 10):
                        cell.alignment = align_center
                    elif c in (11, 12):
                        cell.alignment = align_right; cell.number_format = '#,##0'
                    else:
                        cell.alignment = align_left
                    if c == 13:
                        if 'RỦI RO' in r_text:
                            cell.font = font_alert; cell.fill = fill_alert
                        else:
                            cell.font = font_bold; cell.fill = fill_warn
                rr += 1

            ws_nnt.freeze_panes = 'A6'

        # ==========================================
        # 6. SHEET ĐỐI CHIẾU ĐÚNG KỲ THEO TỪNG KỲ RIÊNG BIỆT (BỔ SUNG NỐI TIẾP)
        # ==========================================
        per_rows = (per_period_report or {}).get('rows') or []
        if per_rows:
            ws_pp = wb.create_sheet(title='Đối chiếu theo Kỳ')
            ws_pp.views.sheetView[0].showGridLines = True

            gran_lbl = "Quý" if (per_period_report or {}).get('granularity') == 'quarter' else "Tháng"
            ws_pp.merge_cells('A1:T1')
            ws_pp['A1'] = f"BẢNG ĐỐI CHIẾU ĐÚNG KỲ THEO TỪNG {gran_lbl.upper()} (TCT vs NỘI BỘ vs TỜ KHAI 01/GTGT)"
            ws_pp['A1'].font = font_title
            ws_pp['A1'].alignment = align_center

            scope_txt = period_scope_label or (per_period_report or {}).get('filter_label', 'Toàn bộ dữ liệu')
            ws_pp.merge_cells('A2:T2')
            ws_pp['A2'] = (
                f"Phạm vi lọc kỳ: {scope_txt}  |  Tổng số kỳ: {len(per_rows)}  |  "
                f"Số kỳ có chênh lệch/cảnh báo: {(per_period_report or {}).get('mismatch_period_count', 0)}"
            )
            ws_pp['A2'].font = font_sub
            ws_pp['A2'].alignment = align_center

            pp_headers = [
                'STT', 'Kỳ tính thuế',
                'SL HĐ MV\n(TCT)', 'Thuế MV\n(TCT)', 'SL HĐ MV\n(Nội bộ)', 'Thuế MV\n(Nội bộ)',
                'Lệch Thuế MV\n(TCT - NB)',
                '[23] GT MV\n(Tờ khai)', '[24] Thuế MV\n(Tờ khai)', 'Lệch Thuế MV\n(HĐ - [24])',
                'SL HĐ BR\n(TCT)', 'Doanh số BR\n(TCT)', 'Thuế BR\n(TCT)',
                'SL HĐ BR\n(Nội bộ)', 'Doanh số BR\n(Nội bộ)', 'Thuế BR\n(Nội bộ)',
                'Lệch Thuế BR\n(TCT - NB)',
                '[34] DT BR\n(Tờ khai)', '[35] Thuế BR\n(Tờ khai)',
                'Đánh giá đúng kỳ'
            ]
            for c_idx, h in enumerate(pp_headers, 1):
                cell = ws_pp.cell(4, c_idx, h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = align_center
                cell.border = border_thin
            ws_pp.row_dimensions[4].height = 30

            pp_row = 5
            for idx_p, pr in enumerate(per_rows, 1):
                vals = [
                    idx_p,
                    pr.get('period_key', ''),
                    pr.get('in_gdt_count', 0),
                    pr.get('in_gdt_thue', 0.0),
                    pr.get('in_nb_count', 0),
                    pr.get('in_nb_thue', 0.0),
                    pr.get('diff_in_gdt_nb_thue', 0.0),
                    pr.get('tk_ct23', 0.0),
                    pr.get('tk_ct24', 0.0),
                    pr.get('diff_in_tk_thue', 0.0),
                    pr.get('out_gdt_count', 0),
                    pr.get('out_gdt_ds', 0.0),
                    pr.get('out_gdt_thue', 0.0),
                    pr.get('out_nb_count', 0),
                    pr.get('out_nb_ds', 0.0),
                    pr.get('out_nb_thue', 0.0),
                    pr.get('diff_out_gdt_nb_thue', 0.0),
                    pr.get('tk_ct34', 0.0),
                    pr.get('tk_ct35', 0.0),
                    pr.get('status', ''),
                ]
                for c_idx, val in enumerate(vals, 1):
                    cell = ws_pp.cell(pp_row, c_idx, val)
                    cell.border = border_thin
                    cell.font = font_regular
                    if c_idx in (1, 2):
                        cell.alignment = align_center
                        if c_idx == 2:
                            cell.font = font_bold
                    elif c_idx == 20:
                        cell.alignment = align_left
                        if val == 'Khớp đúng kỳ':
                            cell.font = font_ok
                            cell.fill = fill_ok
                        elif 'Thiếu' in str(val):
                            cell.font = font_bold
                            cell.fill = fill_warn
                        else:
                            cell.font = font_alert
                            cell.fill = fill_alert
                    else:
                        cell.alignment = align_right
                        cell.number_format = '#,##0'
                        if c_idx in (7, 10, 17) and abs(float(val or 0)) > 1000:
                            cell.font = font_alert
                pp_row += 1

            # Dòng Tổng cộng công thức động SUM
            ws_pp.merge_cells(start_row=pp_row, start_column=1, end_row=pp_row, end_column=2)
            c_tot = ws_pp.cell(pp_row, 1, f"TỔNG CỘNG ({len(per_rows)} KỲ)")
            c_tot.font = font_bold
            c_tot.alignment = align_center
            for c_idx in range(3, 20):
                col_let = get_column_letter(c_idx)
                cs = ws_pp.cell(pp_row, c_idx, f"=SUM({col_let}5:{col_let}{pp_row - 1})")
                cs.font = font_bold
                cs.alignment = align_right
                cs.number_format = '#,##0'
            c_cnt_mm = ws_pp.cell(pp_row, 20, f'=COUNTIF(T5:T{pp_row - 1},"<>Khớp đúng kỳ")&" kỳ cần rà soát"')
            c_cnt_mm.font = font_bold
            c_cnt_mm.alignment = align_center
            for c_idx in range(1, 21):
                cell = ws_pp.cell(pp_row, c_idx)
                cell.fill = fill_section
                cell.border = border_thin

            # Ghi chú cảnh báo lệch kỳ (nếu có) ngay phía dưới bảng
            if period_warnings:
                pp_row += 2
                ws_pp.cell(pp_row, 1, "CẢNH BÁO ĐỘ PHỦ / LỆCH KỲ GIỮA CÁC NGUỒN DỮ LIỆU:").font = font_alert
                for w_txt in period_warnings:
                    pp_row += 1
                    ws_pp.merge_cells(start_row=pp_row, start_column=1, end_row=pp_row, end_column=20)
                    cw = ws_pp.cell(pp_row, 1, f"• {w_txt}")
                    cw.font = font_alert
                    cw.fill = fill_warn
                    cw.alignment = align_left

            ws_pp.freeze_panes = 'C5'
        
        if len(wb.sheetnames) > 1 and default_sheet.title in wb.sheetnames:
            wb.remove(default_sheet)
            
        for sheet in wb.worksheets:
            for col in sheet.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    if cell.row in (1, 2):
                        continue
                    v = str(cell.value or '')
                    if v.startswith('='):
                        v = '123,456,789'
                    if '\n' in v:
                        v = max(v.split('\n'), key=len)
                    max_len = max(max_len, len(v))
                sheet.column_dimensions[col_letter].width = max(max_len + 3, 12)
                
        out_dir = os.path.dirname(os.path.abspath(output_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        wb.save(output_path)
        return output_path

    @staticmethod
    def export_vat_rate_audit_report(
        audit_result: Dict[str, Any],
        output_path: str,
    ) -> str:
        """
        Xuất báo cáo Sổ tay Kiểm tra Thuế suất GTGT (2020 - 2026) gồm:
          - Sheet 'Tổng hợp Thuế suất': Thống kê theo Kết quả đối chiếu & Kỳ chính sách GTGT
          - Sheet 'Chi tiết Thuế suất': Từng dòng hóa đơn kèm thuế suất đúng, chênh lệch và căn cứ pháp lý đầy đủ
        """
        wb = openpyxl.Workbook()
        ws_sum = wb.active
        ws_sum.title = "Tổng hợp Thuế suất"
        ws_sum.views.sheetView[0].showGridLines = True

        font_title = Font(name="Times New Roman", size=14, bold=True, color="1B365D")
        font_sub = Font(name="Times New Roman", size=11, italic=True)
        font_header = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        font_bold = Font(name="Times New Roman", size=11, bold=True)
        font_regular = Font(name="Times New Roman", size=11)
        font_alert = Font(name="Times New Roman", size=11, bold=True, color="9C0006")
        font_ok = Font(name="Times New Roman", size=11, bold=True, color="006100")

        fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        fill_section = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        fill_alert = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        fill_ok = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        fill_warn = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

        border_thin = Border(
            left=Side(style="thin", color="D9D9D9"),
            right=Side(style="thin", color="D9D9D9"),
            top=Side(style="thin", color="D9D9D9"),
            bottom=Side(style="thin", color="D9D9D9"),
        )
        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
        align_right = Alignment(horizontal="right", vertical="center")

        # --- SHEET 1: TỔNG HỢP ---
        ws_sum.cell(1, 1, "BÁO CÁO RÀ SOÁT THUẾ SUẤT GTGT (SỔ TAY 2020 - 2026)").font = font_title
        ws_sum.cell(2, 1, "Đối chiếu 8 kỳ chính sách giảm thuế 8%, nhóm 5%/KCT/KKT, danh mục loại trừ Phụ lục I/II/III và số học tiền thuế").font = font_sub

        # Bảng 1: Theo Kết quả đối chiếu
        ws_sum.cell(4, 1, "1. TỔNG HỢP THEO KẾT QUẢ ĐỐI CHIẾU").font = font_bold
        hdr1 = ["STT", "Kết quả đối chiếu", "Số lượng HĐ", "Tiền hàng chưa thuế", "Tiền thuế gốc", "Chênh lệch (Gốc - Đúng)"]
        for c, h in enumerate(hdr1, 1):
            cell = ws_sum.cell(5, c, h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border_thin
        ws_sum.row_dimensions[5].height = 28

        by_status = audit_result.get("summary_by_status", {})
        sorted_status = sorted(by_status.items(), key=lambda x: -x[1]["count"])
        r_idx = 6
        for idx, (status_lbl, st_data) in enumerate(sorted_status, 1):
            vals = [idx, status_lbl, st_data["count"], st_data["doanh_so"], st_data["tien_thue_goc"], st_data["chenh_lech"]]
            for c, val in enumerate(vals, 1):
                cell = ws_sum.cell(r_idx, c, val)
                cell.border = border_thin
                if c == 1:
                    cell.alignment = align_center
                    cell.font = font_regular
                elif c == 2:
                    cell.alignment = align_left
                    if status_lbl.startswith("Sai"):
                        cell.font = font_alert; cell.fill = fill_alert
                    elif status_lbl.startswith("Đúng"):
                        cell.font = font_ok; cell.fill = fill_ok
                    else:
                        cell.font = font_bold; cell.fill = fill_warn
                else:
                    cell.alignment = align_right
                    cell.number_format = "#,##0"
                    cell.font = font_regular
            r_idx += 1

        tot = audit_result.get("totals", {})
        tot_vals = ["", "TỔNG CỘNG", tot.get("count", 0), tot.get("doanh_so", 0), tot.get("tien_thue_goc", 0), tot.get("chenh_lech", 0)]
        for c, val in enumerate(tot_vals, 1):
            cell = ws_sum.cell(r_idx, c, val)
            cell.font = font_bold
            cell.fill = fill_section
            cell.border = border_thin
            if c >= 3:
                cell.alignment = align_right
                cell.number_format = "#,##0"
            else:
                cell.alignment = align_center

        # Bảng 2: Theo Kỳ chính sách GTGT
        r_idx += 2
        ws_sum.cell(r_idx, 1, "2. TỔNG HỢP THEO KỲ CHÍNH SÁCH GTGT").font = font_bold
        r_idx += 1
        hdr2 = ["STT", "Kỳ chính sách GTGT", "Số lượng HĐ", "Tiền hàng chưa thuế", "Tiền thuế gốc", "Chênh lệch (Gốc - Đúng)"]
        for c, h in enumerate(hdr2, 1):
            cell = ws_sum.cell(r_idx, c, h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border_thin
        ws_sum.row_dimensions[r_idx].height = 28
        r_idx += 1

        by_period = audit_result.get("summary_by_period", {})
        for idx, (per_lbl, p_data) in enumerate(sorted(by_period.items()), 1):
            vals = [idx, per_lbl, p_data["count"], p_data["doanh_so"], p_data["tien_thue_goc"], p_data["chenh_lech"]]
            for c, val in enumerate(vals, 1):
                cell = ws_sum.cell(r_idx, c, val)
                cell.border = border_thin
                cell.font = font_regular
                if c == 1:
                    cell.alignment = align_center
                elif c == 2:
                    cell.alignment = align_left
                else:
                    cell.alignment = align_right
                    cell.number_format = "#,##0"
            r_idx += 1

        for c_idx, width in enumerate([8, 42, 16, 22, 22, 24], 1):
            ws_sum.column_dimensions[get_column_letter(c_idx)].width = width

        # --- SHEET 2: CHI TIẾT TỪNG HÓA ĐƠN ---
        ws_det = wb.create_sheet(title="Chi tiết Thuế suất")
        ws_det.views.sheetView[0].showGridLines = True

        ws_det.cell(1, 1, "CHI TIẾT RÀ SOÁT THUẾ SUẤT GTGT & CĂN CỨ PHÁP LÝ").font = font_title
        ws_det.cell(2, 1, "Tự động phân kỳ chính sách, kiểm tra nhóm 5%/KCT/KKT, danh mục loại trừ và trích dẫn căn cứ chi tiết").font = font_sub

        det_headers = [
            "STT", "File / Sheet nguồn", "Số HĐ", "Ký hiệu", "Ngày HĐ", "MST / NCC", "Tên đối tác",
            "Diễn giải hàng hóa / dịch vụ", "Tiền hàng", "Thuế suất gốc", "Tiền thuế gốc",
            "Kỳ chính sách GTGT", "Nhóm ngành hàng / Dịch vụ", "Thuế suất đúng quy định",
            "Kết quả đối chiếu", "Tiền thuế đúng", "Chênh lệch (Gốc - Đúng)",
            "Căn cứ pháp lý chi tiết (Trích dẫn đầy đủ)"
        ]
        for c, h in enumerate(det_headers, 1):
            cell = ws_det.cell(4, c, h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border_thin
        ws_det.row_dimensions[4].height = 32

        records = audit_result.get("records", [])
        for idx, rec in enumerate(records, 1):
            rr = 4 + idx
            src_lbl = f"{rec.get('source_file', '')} [{rec.get('source_sheet', '')}]".strip()
            vals = [
                idx,
                src_lbl,
                rec.get("so_hd", ""),
                rec.get("ky_hieu", ""),
                rec.get("ngay_hd", ""),
                rec.get("mst", ""),
                rec.get("ten_doi_tac", ""),
                rec.get("dien_giai", ""),
                rec.get("doanh_so", 0.0),
                rec.get("thue_suat_goc_label", ""),
                rec.get("tien_thue", 0.0),
                rec.get("ky_chinh_sach", ""),
                rec.get("nhom_nganh_hang", ""),
                rec.get("thue_suat_dung", ""),
                rec.get("ket_qua_kiem_tra", ""),
                rec.get("tien_thue_dung", None),
                rec.get("chenh_lech_thue", 0.0),
                rec.get("can_cu_phap_ly", ""),
            ]
            status_str = str(rec.get("ket_qua_kiem_tra", ""))
            for c, val in enumerate(vals, 1):
                cell = ws_det.cell(rr, c, val)
                cell.border = border_thin
                cell.font = font_regular
                if c in (1, 3, 4, 5, 6, 10, 14):
                    cell.alignment = align_center
                elif c in (9, 11, 16, 17):
                    cell.alignment = align_right
                    cell.number_format = "#,##0"
                else:
                    cell.alignment = align_left

                if c == 15:
                    if status_str.startswith("Sai"):
                        cell.font = font_alert; cell.fill = fill_alert
                    elif status_str.startswith("Đúng"):
                        cell.font = font_ok; cell.fill = fill_ok
                    else:
                        cell.font = font_bold; cell.fill = fill_warn

        det_widths = [7, 26, 13, 13, 13, 15, 28, 42, 16, 14, 16, 28, 32, 18, 26, 16, 18, 60]
        for c_idx, width in enumerate(det_widths, 1):
            ws_det.column_dimensions[get_column_letter(c_idx)].width = width
        ws_det.freeze_panes = "A5"

        out_dir = os.path.dirname(os.path.abspath(output_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        wb.save(output_path)
        return output_path
