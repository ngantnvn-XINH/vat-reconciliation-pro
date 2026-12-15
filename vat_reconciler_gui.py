# -*- coding: utf-8 -*-
"""
vat_reconciler_gui.py
---------------------
Giao diện đồ họa máy tính để bàn (Desktop GUI - Tkinter) - Phiên bản v1.2:
Dành riêng cho Kế toán thuế, Kiểm toán viên & Đoàn Kiểm tra / Hoàn thuế:
- Tab 1: Đối chiếu Hóa đơn điện tử TCT vs Bảng kê Nội bộ vs Tờ khai 01/GTGT (1 kỳ, cả kỳ hoàn hoặc nhiều năm).
- Tab 2: Tra cứu Danh bạ Mã số thuế & Tình trạng hoạt động Doanh nghiệp từ dữ liệu Tổng cục Thuế (nhập danh sách MST hoặc quét từ file/thư mục Excel bảng kê, xuất ra file Excel Danh bạ MST kèm cảnh báo rủi ro bỏ địa chỉ/ngừng hoạt động).
"""

import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from excel_normalizer import ExcelNormalizer, resolve_input_paths, SUPPORTED_TABULAR_EXTS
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
    get_selectable_years,
    MIN_SELECTABLE_YEAR,
)


PERIOD_MODE_ALL = "Toàn bộ dữ liệu (Không lọc kỳ)"
PERIOD_MODE_MATCH_XML = "Tự động khớp đúng các kỳ có trên Tờ khai XML"
PERIOD_MODE_MONTH = "Theo Tháng (Từ tháng/năm → Đến tháng/năm)"
PERIOD_MODE_QUARTER = "Theo Quý (Từ quý/năm → Đến quý/năm)"
PERIOD_MODE_YEAR = "Theo Năm (Từ năm → Đến năm)"
PERIOD_MODE_DATE_RANGE = "Khoảng ngày (Từ ngày → Đến ngày)"
PERIOD_MODE_LIST = "Chọn kỳ cụ thể (1 hoặc nhiều kỳ)"

PERIOD_MODES = [
    PERIOD_MODE_ALL,
    PERIOD_MODE_MATCH_XML,
    PERIOD_MODE_MONTH,
    PERIOD_MODE_QUARTER,
    PERIOD_MODE_YEAR,
    PERIOD_MODE_DATE_RANGE,
    PERIOD_MODE_LIST,
]


class VatReconcilerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Phần mềm Đối chiếu Thuế GTGT & Tra cứu Danh bạ Mã Số Thuế (GDT) - VAT Reconciliation Pro v1.2")
        self.root.geometry("1120x820")
        self.root.minsize(960, 700)
        
        # Biến Tab 1: Đối chiếu GTGT
        self.var_in_gdt = tk.StringVar()
        self.var_in_nb = tk.StringVar()
        self.var_out_gdt = tk.StringVar()
        self.var_out_nb = tk.StringVar()
        self.var_xml_return = tk.StringVar()
        self.var_nnt_dir = tk.StringVar()
        self.var_out_file = tk.StringVar(value=os.path.abspath("BaoCao_DoiChieu_ThueGTGT.xlsx"))
        self.last_output_path = None

        # Biến Chọn kỳ đối chiếu (Từ kỳ -> Đến kỳ, phạm vi 2010 đến năm hiện tại)
        import datetime as _dt
        _now = _dt.date.today()
        _cur_q = f"Q{(_now.month - 1) // 3 + 1}"
        self.var_period_mode = tk.StringVar(value=PERIOD_MODE_ALL)
        self.var_period_from_month = tk.StringVar(value="01")
        self.var_period_from_year = tk.StringVar(value=str(_now.year))
        self.var_period_to_month = tk.StringVar(value=f"{_now.month:02d}")
        self.var_period_to_year = tk.StringVar(value=str(_now.year))
        self.var_period_from_quarter = tk.StringVar(value="Q1")
        self.var_period_to_quarter = tk.StringVar(value=_cur_q)
        self.var_period_from_date = tk.StringVar(value=f"01/01/{_now.year}")
        self.var_period_to_date = tk.StringVar(value=_now.strftime("%d/%m/%Y"))
        self.var_period_list = tk.StringVar(value="")
        self.var_use_declared_period = tk.BooleanVar(value=False)
        self.scanned_period_coverage = None

        # Biến Tab 2: Tra cứu Danh bạ Mã số thuế
        self.var_mst_files = tk.StringVar()
        self.var_mst_out_file = tk.StringVar(value=os.path.abspath("DanhBa_MaSoThue_DoanhNghiep.xlsx"))
        self.last_mst_output_path = None
        self.mst_results_cache = []

        # Biến Tab 3: Sổ tay Kiểm tra Thuế suất GTGT
        self.var_rate_files = tk.StringVar()
        self.var_rate_out_file = tk.StringVar(value=os.path.abspath("KetQua_RaSoat_ThueSuat_GTGT.xlsx"))
        self.last_rate_output_path = None
        
        self.create_widgets()
        
    def create_widgets(self):
        # 1. Header Frame
        header_frame = tk.Frame(self.root, bg="#1F4E79", height=64)
        header_frame.pack(fill=tk.X)
        
        lbl_title = tk.Label(
            header_frame, 
            text="HỆ THỐNG ĐỐI CHIẾU THUẾ GTGT ĐA KỲ & TRA CỨU DANH BẠ MÃ SỐ THUẾ (CỤC THUẾ)", 
            font=("Segoe UI", 12, "bold"), 
            fg="white", 
            bg="#1F4E79"
        )
        lbl_title.pack(pady=(10, 2))
        
        lbl_sub = tk.Label(
            header_frame, 
            text="Đối chiếu HĐĐT TCT vs Bảng kê nhiều kỳ vs 01/GTGT  |  Tra cứu hàng loạt Tình trạng hoạt động & Địa chỉ Doanh nghiệp theo MST", 
            font=("Segoe UI", 9, "italic"), 
            fg="#D9E1F2", 
            bg="#1F4E79"
        )
        lbl_sub.pack(pady=(0, 10))
        
        # 2. Notebook 2 Tabs
        style = ttk.Style()
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[14, 6])

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        self.tab_reconcile = tk.Frame(self.notebook, padx=10, pady=8)
        self.tab_mst = tk.Frame(self.notebook, padx=10, pady=8)
        self.tab_rate = tk.Frame(self.notebook, padx=10, pady=8)
        self.tab_hddt = tk.Frame(self.notebook, padx=10, pady=8)

        self.notebook.add(self.tab_reconcile, text="  1. Đối chiếu Hóa đơn & Tờ khai GTGT (Đa kỳ / Nhiều năm)  ")
        self.notebook.add(self.tab_mst, text="  2. Tra cứu Danh bạ Mã số thuế & Tình trạng hoạt động (Cục Thuế)  ")
        self.notebook.add(self.tab_rate, text="  3. Sổ tay Kiểm tra Thuế suất GTGT (2020 - 2026)  ")
        self.notebook.add(self.tab_hddt, text="  4. Tải HĐĐT Trực tuyến (GDT + OCR)  ")

        self._build_reconcile_tab(self.tab_reconcile)
        self._build_mst_tab(self.tab_mst)
        self._build_rate_audit_tab(self.tab_rate)
        self._build_hddt_tab(self.tab_hddt)

    def _build_reconcile_tab(self, main_frame):
        grp_input = tk.LabelFrame(
            main_frame,
            text="  1. Chọn hồ sơ & dữ liệu (Chọn 1 file, Nhiều file hoặc Cả thư mục GTGT theo kỳ hoàn / nhiều năm)  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79",
            padx=10,
            pady=8
        )
        grp_input.pack(fill=tk.X, pady=(0, 10))
        
        def add_multi_source_row(parent, row, label_text, var_holder, file_types):
            lbl = tk.Label(parent, text=label_text, width=28, anchor="w", font=("Segoe UI", 9))
            lbl.grid(row=row, column=0, sticky="w", pady=3)
            
            entry = tk.Entry(parent, textvariable=var_holder, font=("Segoe UI", 9))
            entry.grid(row=row, column=1, sticky="ew", padx=5, pady=3)
            
            def browse_files():
                fns = filedialog.askopenfilenames(
                    title=f"Chọn 1 hoặc nhiều file cho: {label_text}",
                    filetypes=file_types
                )
                if fns:
                    norm_paths = [os.path.normpath(f) for f in fns]
                    cur = var_holder.get().strip()
                    if cur:
                        combined = cur + "; " + "; ".join(norm_paths)
                    else:
                        combined = "; ".join(norm_paths)
                    var_holder.set(combined)

            def browse_folder():
                folder = filedialog.askdirectory(
                    title=f"Chọn thư mục chứa dữ liệu cho: {label_text}"
                )
                if folder:
                    norm_folder = os.path.normpath(folder)
                    cur = var_holder.get().strip()
                    if cur:
                        var_holder.set(cur + "; " + norm_folder)
                    else:
                        var_holder.set(norm_folder)

            def clear_val():
                var_holder.set("")

            btn_files = tk.Button(
                parent, text="Chọn (nhiều) file...", command=browse_files,
                width=15, bg="#E1EBF5", font=("Segoe UI", 8)
            )
            btn_files.grid(row=row, column=2, padx=2, pady=3)

            btn_dir = tk.Button(
                parent, text="Chọn cả thư mục...", command=browse_folder,
                width=15, bg="#D9E1F2", font=("Segoe UI", 8, "bold"), fg="#1F4E79"
            )
            btn_dir.grid(row=row, column=3, padx=2, pady=3)

            btn_clr = tk.Button(
                parent, text="Xóa", command=clear_val,
                width=5, bg="#F2F2F2", font=("Segoe UI", 8)
            )
            btn_clr.grid(row=row, column=4, padx=(2, 0), pady=3)
            
        grp_input.columnconfigure(1, weight=1)
        excel_types = [("Excel / CSV Files", "*.xlsx *.xls *.csv"), ("All Files", "*.*")]
        xml_types = [("XML Tờ khai 01/GTGT", "*.xml"), ("All Files", "*.*")]
        
        add_multi_source_row(grp_input, 0, "HĐĐT Mua vào (Tải từ TCT):", self.var_in_gdt, excel_types)
        add_multi_source_row(grp_input, 1, "Bảng kê Mua vào (Nội bộ):", self.var_in_nb, excel_types)
        add_multi_source_row(grp_input, 2, "HĐĐT Bán ra (Tải từ TCT):", self.var_out_gdt, excel_types)
        add_multi_source_row(grp_input, 3, "Bảng kê Bán ra (Nội bộ):", self.var_out_nb, excel_types)
        add_multi_source_row(grp_input, 4, "Tờ khai thuế 01/GTGT (XML):", self.var_xml_return, xml_types)
        add_multi_source_row(grp_input, 5, "Danh bạ Trạng thái NNT (Rủi ro):", self.var_nnt_dir, excel_types)
        
        lbl_out = tk.Label(grp_input, text="Nơi lưu file Excel kết quả:", width=28, anchor="w", font=("Segoe UI", 9, "bold"))
        lbl_out.grid(row=6, column=0, sticky="w", pady=(8, 3))
        entry_out = tk.Entry(grp_input, textvariable=self.var_out_file, font=("Segoe UI", 9))
        entry_out.grid(row=6, column=1, sticky="ew", padx=5, pady=(8, 3))
        def browse_out():
            fn = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
            if fn:
                self.var_out_file.set(os.path.normpath(fn))
        btn_out = tk.Button(grp_input, text="Đổi vị trí lưu...", command=browse_out, width=15, bg="#E1EBF5", font=("Segoe UI", 8))
        btn_out.grid(row=6, column=2, padx=2, pady=(8, 3))

        # 1B. Khung Chọn kỳ đối chiếu (Từ kỳ -> Đến kỳ, năm 2010 -> năm hiện tại)
        grp_period = tk.LabelFrame(
            main_frame,
            text=f"  1B. Chọn phạm vi kỳ đối chiếu (Từ kỳ → Đến kỳ | Năm {MIN_SELECTABLE_YEAR} → hiện tại, tránh lệch chéo kỳ)  ",
            font=("Segoe UI", 9, "bold"),
            fg="#1F4E79",
            padx=10,
            pady=6,
        )
        grp_period.pack(fill=tk.X, pady=(0, 8))

        p_row1 = tk.Frame(grp_period)
        p_row1.pack(fill=tk.X, pady=(0, 4))

        tk.Label(p_row1, text="Phạm vi kỳ so sánh:", width=17, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.cmb_period_mode = ttk.Combobox(
            p_row1,
            textvariable=self.var_period_mode,
            values=PERIOD_MODES,
            state="readonly",
            width=40,
            font=("Segoe UI", 9),
        )
        self.cmb_period_mode.pack(side=tk.LEFT, padx=(0, 10))
        self.cmb_period_mode.bind("<<ComboboxSelected>>", lambda _e: self._refresh_period_controls())

        self.period_detail_frame = tk.Frame(p_row1)
        self.period_detail_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)

        p_row2 = tk.Frame(grp_period)
        p_row2.pack(fill=tk.X)

        tk.Checkbutton(
            p_row2,
            text='Ưu tiên lọc Bảng kê Nội bộ theo cột "Kỳ kê khai" (nếu có)',
            variable=self.var_use_declared_period,
            font=("Segoe UI", 8),
        ).pack(side=tk.LEFT)

        self.btn_scan_periods = tk.Button(
            p_row2,
            text="🔎 Quét kỳ từ dữ liệu",
            command=self.start_scan_periods,
            bg="#FFF2CC",
            fg="#7F6000",
            font=("Segoe UI", 8, "bold"),
            padx=8,
        )
        self.btn_scan_periods.pack(side=tk.RIGHT, padx=(4, 0))

        self.btn_pick_common = tk.Button(
            p_row2,
            text="⚡ Chọn kỳ chung",
            command=self.apply_common_periods,
            bg="#E2EFDA",
            fg="#385623",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            state=tk.DISABLED,
        )
        self.btn_pick_common.pack(side=tk.RIGHT, padx=(4, 0))

        self.lbl_period_scan_status = tk.Label(
            p_row2,
            text="Mẹo: Chọn 'Từ kỳ → Đến kỳ' hoặc bấm 'Quét kỳ từ dữ liệu' để tự khớp đúng kỳ giữa TCT / Nội bộ / XML.",
            font=("Segoe UI", 8, "italic"),
            fg="#595959",
            anchor="e",
        )
        self.lbl_period_scan_status.pack(side=tk.RIGHT, padx=(8, 4))

        self._refresh_period_controls()
        
        btn_frame = tk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.btn_run = tk.Button(
            btn_frame, 
            text="▶ THỰC HIỆN ĐỐI CHIẾU SỐ LIỆU", 
            font=("Segoe UI", 11, "bold"), 
            bg="#2E75B6", 
            fg="white", 
            padx=15, 
            pady=6,
            command=self.start_reconciliation
        )
        self.btn_run.pack(side=tk.LEFT, padx=(0, 10))
        
        self.btn_open_excel = tk.Button(
            btn_frame, 
            text="📊 Mở File Excel Báo Cáo", 
            font=("Segoe UI", 10, "bold"), 
            bg="#385623", 
            fg="white", 
            padx=15, 
            pady=6,
            state=tk.DISABLED,
            command=self.open_result_file
        )
        self.btn_open_excel.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_send_mst = tk.Button(
            btn_frame,
            text="🔍 Chuyển toàn bộ MST hóa đơn sang Tab Tra cứu Tình trạng HĐ",
            font=("Segoe UI", 9, "bold"),
            bg="#D9E1F2",
            fg="#1F4E79",
            padx=12,
            pady=6,
            command=self.transfer_invoices_msts_to_lookup_tab
        )
        self.btn_send_mst.pack(side=tk.LEFT)
        
        paned = ttk.PanedWindow(main_frame, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True)
        
        tree_frame = tk.LabelFrame(
            paned,
            text="  2. Bảng đối chiếu nhanh các chỉ tiêu Tờ khai GTGT (01/GTGT - 1 kỳ hoặc Tổng hợp cả kỳ hoàn / nhiều năm)  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79"
        )
        paned.add(tree_frame, weight=3)
        
        cols = ("ma_ct", "ten_ct", "so_hd", "so_tk", "chenh_lech", "danh_gia")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=6)
        self.tree.heading("ma_ct", text="Chỉ tiêu")
        self.tree.heading("ten_ct", text="Tên chỉ tiêu tờ khai 01/GTGT")
        self.tree.heading("so_hd", text="Số HĐ / Bảng kê")
        self.tree.heading("so_tk", text="Số trên Tờ khai (Tổng kỳ)")
        self.tree.heading("chenh_lech", text="Chênh lệch")
        self.tree.heading("danh_gia", text="Trạng thái khớp")
        
        self.tree.column("ma_ct", width=70, anchor="center")
        self.tree.column("ten_ct", width=300, anchor="w")
        self.tree.column("so_hd", width=135, anchor="e")
        self.tree.column("so_tk", width=135, anchor="e")
        self.tree.column("chenh_lech", width=135, anchor="e")
        self.tree.column("danh_gia", width=150, anchor="center")
        
        tree_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0), pady=5)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y, pady=5)
        
        log_frame = tk.LabelFrame(paned, text="  3. Nhật ký tiến trình chuẩn hóa & kiểm tra  ", font=("Segoe UI", 10, "bold"), fg="#1F4E79")
        paned.add(log_frame, weight=2)
        
        self.txt_log = tk.Text(log_frame, font=("Consolas", 9), bg="#F8F9FA", wrap=tk.WORD)
        log_scroll = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=log_scroll.set)
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0), pady=5)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y, pady=5)

    def _build_mst_tab(self, parent):
        # Khung nhập dữ liệu MST
        top_frame = tk.LabelFrame(
            parent,
            text="  1. Nhập danh sách Mã số thuế hoặc Chọn File / Thư mục Excel Bảng kê chứa MST  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79",
            padx=10,
            pady=8
        )
        top_frame.pack(fill=tk.X, pady=(0, 8))

        # Dòng 1: Chọn file/thư mục Excel chứa cột MST
        file_row = tk.Frame(top_frame)
        file_row.pack(fill=tk.X, pady=(0, 6))

        tk.Label(file_row, text="Trích xuất MST từ File/Thư mục Excel:", width=30, anchor="w", font=("Segoe UI", 9)).pack(side=tk.LEFT)
        entry_mst_files = tk.Entry(file_row, textvariable=self.var_mst_files, font=("Segoe UI", 9))
        entry_mst_files.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        def browse_mst_files():
            fns = filedialog.askopenfilenames(
                title="Chọn 1 hoặc nhiều file Excel/CSV chứa Mã số thuế",
                filetypes=[("Excel / CSV Files", "*.xlsx *.xls *.csv"), ("All Files", "*.*")]
            )
            if fns:
                norm_paths = [os.path.normpath(f) for f in fns]
                cur = self.var_mst_files.get().strip()
                self.var_mst_files.set((cur + "; " if cur else "") + "; ".join(norm_paths))
                self._extract_msts_from_selected_paths()

        def browse_mst_folder():
            folder = filedialog.askdirectory(title="Chọn thư mục chứa các file Excel/CSV có Mã số thuế")
            if folder:
                norm_folder = os.path.normpath(folder)
                cur = self.var_mst_files.get().strip()
                self.var_mst_files.set((cur + "; " if cur else "") + norm_folder)
                self._extract_msts_from_selected_paths()

        tk.Button(file_row, text="Chọn (nhiều) file...", command=browse_mst_files, width=15, bg="#E1EBF5", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)
        tk.Button(file_row, text="Chọn cả thư mục...", command=browse_mst_folder, width=15, bg="#D9E1F2", font=("Segoe UI", 8, "bold"), fg="#1F4E79").pack(side=tk.LEFT, padx=2)
        tk.Button(file_row, text="Nạp MST vào ô dưới", command=self._extract_msts_from_selected_paths, width=16, bg="#E2EFDA", font=("Segoe UI", 8, "bold"), fg="#385623").pack(side=tk.LEFT, padx=2)

        # Dòng 2: Ô dán trực tiếp danh sách MST
        paste_frame = tk.Frame(top_frame)
        paste_frame.pack(fill=tk.X, pady=(2, 6))

        lbl_paste = tk.Label(
            paste_frame,
            text="Danh sách MST cần tra cứu:\n(Mỗi dòng 1 MST, hoặc cách\nnhau bởi dấu phẩy / khoảng trắng)\nHỗ trợ MST 10 số & 13 số",
            width=30,
            anchor="nw",
            justify=tk.LEFT,
            font=("Segoe UI", 9)
        )
        lbl_paste.pack(side=tk.LEFT, anchor="n")

        txt_container = tk.Frame(paste_frame)
        txt_container.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        self.txt_mst_input = tk.Text(txt_container, height=5, font=("Consolas", 10))
        mst_in_scroll = ttk.Scrollbar(txt_container, orient=tk.VERTICAL, command=self.txt_mst_input.yview)
        self.txt_mst_input.configure(yscrollcommand=mst_in_scroll.set)
        self.txt_mst_input.pack(side=tk.LEFT, fill=tk.X, expand=True)
        mst_in_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        side_btns = tk.Frame(paste_frame)
        side_btns.pack(side=tk.LEFT, anchor="n", padx=2)
        tk.Button(
            side_btns,
            text="Xóa danh sách",
            command=lambda: (self.txt_mst_input.delete("1.0", tk.END), self.var_mst_files.set("")),
            width=15,
            bg="#F2F2F2",
            font=("Segoe UI", 8)
        ).pack(pady=(0, 4))

        # Dòng 3: Nơi lưu file Excel Danh bạ MST
        out_row = tk.Frame(top_frame)
        out_row.pack(fill=tk.X, pady=(4, 0))
        tk.Label(out_row, text="Nơi lưu file Excel Danh bạ MST:", width=30, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Entry(out_row, textvariable=self.var_mst_out_file, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        def browse_mst_out():
            fn = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
            if fn:
                self.var_mst_out_file.set(os.path.normpath(fn))

        tk.Button(out_row, text="Đổi vị trí lưu...", command=browse_mst_out, width=15, bg="#E1EBF5", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)

        # Cụm nút hành động Tab 2
        action_frame = tk.Frame(parent)
        action_frame.pack(fill=tk.X, pady=(0, 8))

        self.btn_mst_run = tk.Button(
            action_frame,
            text="🔍 TRA CỨU TÌNH TRẠNG HOẠT ĐỘNG & XUẤT EXCEL DANH BẠ MST",
            font=("Segoe UI", 11, "bold"),
            bg="#2E75B6",
            fg="white",
            padx=15,
            pady=6,
            command=self.start_mst_lookup
        )
        self.btn_mst_run.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_mst_main_status = tk.Button(
            action_frame,
            text="⚡ Lập biểu TRANG_THAI_MST_CHINH (Độc lập)",
            font=("Segoe UI", 10, "bold"),
            bg="#0F766E",
            fg="white",
            padx=12,
            pady=6,
            command=self.start_main_mst_status_lookup
        )
        self.btn_mst_main_status.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_mst_open_excel = tk.Button(
            action_frame,
            text="📊 Mở File Excel Danh Bạ MST",
            font=("Segoe UI", 10, "bold"),
            bg="#385623",
            fg="white",
            padx=15,
            pady=6,
            state=tk.DISABLED,
            command=self.open_mst_result_file
        )
        self.btn_mst_open_excel.pack(side=tk.LEFT, padx=(0, 15))

        self.lbl_mst_status = tk.Label(
            action_frame,
            text="Sẵn sàng tra cứu dữ liệu đồng bộ từ Tổng cục Thuế (gdt.gov.vn)",
            font=("Segoe UI", 9, "italic"),
            fg="#1F4E79"
        )
        self.lbl_mst_status.pack(side=tk.LEFT)

        # Bảng kết quả trực tiếp
        res_frame = tk.LabelFrame(
            parent,
            text="  2. Kết quả tra cứu Danh bạ Người nộp thuế (Tình trạng hoạt động, Phân loại rủi ro, Địa chỉ, Người đại diện)  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79"
        )
        res_frame.pack(fill=tk.BOTH, expand=True)

        mst_cols = ("stt", "mst", "ten_nnt", "tinh_trang", "rui_ro", "dia_chi", "dai_dien")
        self.tree_mst = ttk.Treeview(res_frame, columns=mst_cols, show="headings", height=14)
        self.tree_mst.heading("stt", text="STT")
        self.tree_mst.heading("mst", text="Mã số thuế")
        self.tree_mst.heading("ten_nnt", text="Tên doanh nghiệp / Người nộp thuế")
        self.tree_mst.heading("tinh_trang", text="Tình trạng hoạt động (Cục Thuế)")
        self.tree_mst.heading("rui_ro", text="Đánh giá rủi ro")
        self.tree_mst.heading("dia_chi", text="Địa chỉ trụ sở đăng ký thuế")
        self.tree_mst.heading("dai_dien", text="Người đại diện")

        self.tree_mst.column("stt", width=45, anchor="center")
        self.tree_mst.column("mst", width=110, anchor="center")
        self.tree_mst.column("ten_nnt", width=250, anchor="w")
        self.tree_mst.column("tinh_trang", width=210, anchor="w")
        self.tree_mst.column("rui_ro", width=165, anchor="center")
        self.tree_mst.column("dia_chi", width=260, anchor="w")
        self.tree_mst.column("dai_dien", width=120, anchor="w")

        self.tree_mst.tag_configure("risk_high", background="#FFC7CE", foreground="#9C0006")
        self.tree_mst.tag_configure("risk_warn", background="#FFEB9C", foreground="#9C6500")
        self.tree_mst.tag_configure("risk_ok", background="#C6EFCE", foreground="#006100")

        mst_yscroll = ttk.Scrollbar(res_frame, orient=tk.VERTICAL, command=self.tree_mst.yview)
        mst_xscroll = ttk.Scrollbar(res_frame, orient=tk.HORIZONTAL, command=self.tree_mst.xview)
        self.tree_mst.configure(yscrollcommand=mst_yscroll.set, xscrollcommand=mst_xscroll.set)
        self.tree_mst.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=(5, 0), pady=(5, 0))
        mst_xscroll.pack(side=tk.BOTTOM, fill=tk.X, padx=(5, 0))
        mst_yscroll.pack(side=tk.RIGHT, fill=tk.Y, pady=5)

    def _extract_msts_from_selected_paths(self):
        paths = self.var_mst_files.get().strip()
        if not paths:
            messagebox.showwarning("Chưa chọn file", "Vui lòng chọn file hoặc thư mục Excel/CSV trước!")
            return
        msts = MstLookupEngine.extract_msts_from_files(paths)
        if not msts:
            messagebox.showinfo("Không tìm thấy MST", "Không tìm thấy Mã số thuế hợp lệ (10 số hoặc 13 số) trong các file đã chọn.")
            return
        cur_txt = self.txt_mst_input.get("1.0", tk.END).strip()
        existing = MstLookupEngine.extract_msts_from_text(cur_txt)
        merged = list(existing)
        seen = set(existing)
        for m in msts:
            if m not in seen:
                seen.add(m)
                merged.append(m)
        self.txt_mst_input.delete("1.0", tk.END)
        self.txt_mst_input.insert(tk.END, "\n".join(merged))
        self.lbl_mst_status.config(text=f"Đã trích xuất và nạp {len(merged):,} Mã số thuế duy nhất vào danh sách.")

    def transfer_invoices_msts_to_lookup_tab(self):
        sources = [
            self.var_in_gdt.get().strip(),
            self.var_in_nb.get().strip(),
            self.var_out_gdt.get().strip(),
            self.var_out_nb.get().strip(),
        ]
        valid_sources = [s for s in sources if s]
        if not valid_sources:
            messagebox.showwarning("Chưa có file ở Tab 1", "Vui lòng chọn file/thư mục hóa đơn hoặc bảng kê ở Tab 1 trước!")
            return
        combined_paths = "; ".join(valid_sources)
        self.var_mst_files.set(combined_paths)
        self.notebook.select(self.tab_mst)
        self._extract_msts_from_selected_paths()

    def start_mst_lookup(self):
        raw_text = self.txt_mst_input.get("1.0", tk.END).strip()
        mst_list = MstLookupEngine.extract_msts_from_text(raw_text)

        if not mst_list and self.var_mst_files.get().strip():
            mst_list = MstLookupEngine.extract_msts_from_files(self.var_mst_files.get().strip())
            if mst_list:
                self.txt_mst_input.delete("1.0", tk.END)
                self.txt_mst_input.insert(tk.END, "\n".join(mst_list))

        if not mst_list:
            messagebox.showwarning(
                "Chưa có Mã số thuế",
                "Vui lòng dán danh sách Mã số thuế vào ô nhập hoặc chọn file/thư mục Excel chứa MST!"
            )
            return

        self.btn_mst_run.config(state=tk.DISABLED)
        self.btn_mst_open_excel.config(state=tk.DISABLED)
        for row in self.tree_mst.get_children():
            self.tree_mst.delete(row)

        self.lbl_mst_status.config(text=f"Đang tra cứu 0/{len(mst_list):,} Mã số thuế từ dữ liệu Cục Thuế...")
        threading.Thread(target=self._run_mst_lookup_thread, args=(mst_list,), daemon=True).start()

    def _run_mst_lookup_thread(self, mst_list):
        try:
            def on_progress(done_cnt, total_cnt, last_res):
                self.root.after(
                    0,
                    lambda d=done_cnt, t=total_cnt, r=last_res: self.lbl_mst_status.config(
                        text=f"Đang tra cứu {d:,}/{t:,} MST... ({r.get('mst')}: {r.get('ten_nnt') or r.get('tinh_trang')})"
                    )
                )

            results = MstLookupEngine.lookup_batch(mst_list, max_workers=3, progress_fn=on_progress)
            self.mst_results_cache = results

            def populate_table():
                for idx, item in enumerate(results, 1):
                    risk = item.get("phan_loai_rui_ro", "")
                    if "RỦI RO CAO" in risk:
                        tag = "risk_high"
                    elif "CẢNH BÁO" in risk or "Không tìm thấy" in risk:
                        tag = "risk_warn"
                    elif "An toàn" in risk:
                        tag = "risk_ok"
                    else:
                        tag = ""
                    self.tree_mst.insert(
                        "",
                        tk.END,
                        values=(
                            idx,
                            item.get("mst", ""),
                            item.get("ten_nnt", ""),
                            item.get("tinh_trang", ""),
                            risk,
                            item.get("dia_chi", ""),
                            item.get("nguoi_dai_dien", ""),
                        ),
                        tags=(tag,) if tag else ()
                    )

            self.root.after(0, populate_table)

            out_path = self.var_mst_out_file.get().strip() or os.path.abspath("DanhBa_MaSoThue_DoanhNghiep.xlsx")
            saved = MstLookupEngine.export_directory_to_excel(results, out_path)
            self.last_mst_output_path = os.path.abspath(saved)

            active_cnt = sum(1 for r in results if "An toàn" in r.get("phan_loai_rui_ro", ""))
            risk_cnt = sum(1 for r in results if "RỦI RO CAO" in r.get("phan_loai_rui_ro", ""))

            def on_done():
                self.lbl_mst_status.config(
                    text=f"Hoàn tất {len(results):,} MST (Đang hoạt động: {active_cnt:,} | Rủi ro cao: {risk_cnt:,}). Đã xuất Excel: {self.last_mst_output_path}"
                )
                self.btn_mst_open_excel.config(state=tk.NORMAL)
                messagebox.showinfo(
                    "Tra cứu & Xuất Danh bạ MST thành công",
                    f"Đã tra cứu hoàn tất {len(results):,} Mã số thuế!\n"
                    f"- Đang hoạt động (An toàn): {active_cnt:,}\n"
                    f"- Rủi ro cao (Bỏ địa chỉ / Ngừng HĐ): {risk_cnt:,}\n\n"
                    f"File Excel Danh bạ đã lưu tại:\n{self.last_mst_output_path}"
                )

            self.root.after(0, on_done)
        except Exception as e:
            err_msg = str(e)
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Lỗi tra cứu MST", f"Đã xảy ra lỗi:\n{m}"))
        finally:
            self.root.after(0, lambda: self.btn_mst_run.config(state=tk.NORMAL))

    def open_mst_result_file(self):
        if self.last_mst_output_path and os.path.exists(self.last_mst_output_path):
            os.startfile(self.last_mst_output_path)
        else:
            messagebox.showwarning("Chưa có file", "Chưa có file Excel Danh bạ MST để mở!")

    def log(self, msg):
        self.txt_log.insert(tk.END, msg + "\n")
        self.txt_log.see(tk.END)
        self.root.update_idletasks()
        
    def _refresh_period_controls(self):
        for w in self.period_detail_frame.winfo_children():
            w.destroy()

        mode = self.var_period_mode.get()
        years_vals = [str(y) for y in get_selectable_years(MIN_SELECTABLE_YEAR)]
        if self.scanned_period_coverage and self.scanned_period_coverage.get("all_years"):
            merged_y = sorted(set(years_vals) | set(self.scanned_period_coverage["all_years"]))
            years_vals = merged_y

        if mode == PERIOD_MODE_ALL:
            tk.Label(
                self.period_detail_frame,
                text="So sánh tất cả hóa đơn & tờ khai đã nạp (tự cảnh báo nếu lệch kỳ giữa các nguồn)",
                font=("Segoe UI", 8, "italic"),
                fg="#595959",
            ).pack(side=tk.LEFT)
        elif mode == PERIOD_MODE_MATCH_XML:
            tk.Label(
                self.period_detail_frame,
                text="Tự động lọc hóa đơn/bảng kê khớp đúng các kỳ có trong Tờ khai XML 01/GTGT",
                font=("Segoe UI", 8, "italic"),
                fg="#1F4E79",
            ).pack(side=tk.LEFT)
        elif mode == PERIOD_MODE_MONTH:
            tk.Label(self.period_detail_frame, text="Từ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_from_month,
                values=[f"{m:02d}" for m in range(1, 13)],
                state="readonly",
                width=3,
            ).pack(side=tk.LEFT, padx=(3, 1))
            tk.Label(self.period_detail_frame, text="/", font=("Segoe UI", 9)).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_from_year,
                values=years_vals,
                state="readonly",
                width=5,
            ).pack(side=tk.LEFT, padx=(1, 10))

            tk.Label(self.period_detail_frame, text="→ Đến:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_to_month,
                values=[f"{m:02d}" for m in range(1, 13)],
                state="readonly",
                width=3,
            ).pack(side=tk.LEFT, padx=(3, 1))
            tk.Label(self.period_detail_frame, text="/", font=("Segoe UI", 9)).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_to_year,
                values=years_vals,
                state="readonly",
                width=5,
            ).pack(side=tk.LEFT, padx=(1, 0))
        elif mode == PERIOD_MODE_QUARTER:
            tk.Label(self.period_detail_frame, text="Từ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_from_quarter,
                values=["Q1", "Q2", "Q3", "Q4"],
                state="readonly",
                width=3,
            ).pack(side=tk.LEFT, padx=(3, 1))
            tk.Label(self.period_detail_frame, text="/", font=("Segoe UI", 9)).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_from_year,
                values=years_vals,
                state="readonly",
                width=5,
            ).pack(side=tk.LEFT, padx=(1, 10))

            tk.Label(self.period_detail_frame, text="→ Đến:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_to_quarter,
                values=["Q1", "Q2", "Q3", "Q4"],
                state="readonly",
                width=3,
            ).pack(side=tk.LEFT, padx=(3, 1))
            tk.Label(self.period_detail_frame, text="/", font=("Segoe UI", 9)).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_to_year,
                values=years_vals,
                state="readonly",
                width=5,
            ).pack(side=tk.LEFT, padx=(1, 0))
        elif mode == PERIOD_MODE_YEAR:
            tk.Label(self.period_detail_frame, text="Từ năm:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_from_year,
                values=years_vals,
                state="readonly",
                width=6,
            ).pack(side=tk.LEFT, padx=(4, 12))
            tk.Label(self.period_detail_frame, text="→ Đến năm:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            ttk.Combobox(
                self.period_detail_frame,
                textvariable=self.var_period_to_year,
                values=years_vals,
                state="readonly",
                width=6,
            ).pack(side=tk.LEFT, padx=(4, 0))
        elif mode == PERIOD_MODE_DATE_RANGE:
            tk.Label(self.period_detail_frame, text="Từ ngày:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            tk.Entry(self.period_detail_frame, textvariable=self.var_period_from_date, width=12, font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(4, 10))
            tk.Label(self.period_detail_frame, text="→ Đến ngày:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
            tk.Entry(self.period_detail_frame, textvariable=self.var_period_to_date, width=12, font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(4, 0))
        elif mode == PERIOD_MODE_LIST:
            tk.Entry(
                self.period_detail_frame,
                textvariable=self.var_period_list,
                width=28,
                font=("Segoe UI", 9),
            ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))
            tk.Button(
                self.period_detail_frame,
                text="Chọn từ DS...",
                command=self.open_period_picker_dialog,
                bg="#E1EBF5",
                font=("Segoe UI", 8),
            ).pack(side=tk.LEFT)

    def _build_period_filter_from_ui(self) -> PeriodFilter:
        mode = self.var_period_mode.get()
        use_decl = bool(self.var_use_declared_period.get())
        if mode == PERIOD_MODE_ALL:
            return PeriodFilter.all_periods()
        if mode == PERIOD_MODE_MATCH_XML:
            return PeriodFilter.for_match_xml(use_declared_period_for_internal=use_decl)
        if mode == PERIOD_MODE_MONTH:
            m1 = int(self.var_period_from_month.get().strip())
            y1 = int(self.var_period_from_year.get().strip())
            m2 = int(self.var_period_to_month.get().strip())
            y2 = int(self.var_period_to_year.get().strip())
            return PeriodFilter.for_month_range(
                y1, m1, y2, m2, use_declared_period_for_internal=use_decl
            )
        if mode == PERIOD_MODE_QUARTER:
            q1 = int(self.var_period_from_quarter.get().strip().upper().replace("Q", ""))
            y1 = int(self.var_period_from_year.get().strip())
            q2 = int(self.var_period_to_quarter.get().strip().upper().replace("Q", ""))
            y2 = int(self.var_period_to_year.get().strip())
            return PeriodFilter.for_quarter_range(
                y1, q1, y2, q2, use_declared_period_for_internal=use_decl
            )
        if mode == PERIOD_MODE_YEAR:
            y1 = int(self.var_period_from_year.get().strip())
            y2 = int(self.var_period_to_year.get().strip())
            return PeriodFilter.for_year_range(
                y1, y2, use_declared_period_for_internal=use_decl
            )
        if mode == PERIOD_MODE_DATE_RANGE:
            return PeriodFilter.for_date_range(
                self.var_period_from_date.get().strip(),
                self.var_period_to_date.get().strip(),
                use_declared_period_for_internal=use_decl,
            )
        if mode == PERIOD_MODE_LIST:
            raw_spec = self.var_period_list.get().strip()
            if not raw_spec:
                raise ValueError("Vui lòng nhập hoặc chọn ít nhất 1 kỳ (VD: Q1/2022..Q4/2024 hoặc 07/2024, 08/2024).")
            return PeriodFilter.from_spec(period_spec=raw_spec, use_declared_period_for_internal=use_decl)
        return PeriodFilter.all_periods()

    def start_scan_periods(self):
        in_gdt = self.var_in_gdt.get().strip()
        in_nb = self.var_in_nb.get().strip()
        out_gdt = self.var_out_gdt.get().strip()
        out_nb = self.var_out_nb.get().strip()
        xml_ret = self.var_xml_return.get().strip()
        if not (in_gdt or in_nb or out_gdt or out_nb or xml_ret):
            messagebox.showwarning("Chưa chọn dữ liệu", "Vui lòng chọn ít nhất 1 file/thư mục hóa đơn, bảng kê hoặc XML trước khi quét kỳ!")
            return
        use_decl = bool(self.var_use_declared_period.get())
        self.btn_scan_periods.config(state=tk.DISABLED)
        self.lbl_period_scan_status.config(text="Đang quét các kỳ tính thuế có trong dữ liệu đã chọn...", fg="#1F4E79")
        threading.Thread(
            target=self._run_scan_periods_worker,
            args=(in_gdt, in_nb, out_gdt, out_nb, xml_ret, use_decl),
            daemon=True,
        ).start()

    def _run_scan_periods_worker(self, in_gdt, in_nb, out_gdt, out_nb, xml_ret, use_decl):
        try:
            in_gdt_list = ExcelNormalizer.normalize_multiple_sources(in_gdt, deduplicate=True, invoice_side='in') if in_gdt else []
            in_nb_list = ExcelNormalizer.normalize_multiple_sources(in_nb, deduplicate=False, invoice_side='in') if in_nb else []
            out_gdt_list = ExcelNormalizer.normalize_multiple_sources(out_gdt, deduplicate=True, invoice_side='out') if out_gdt else []
            out_nb_list = ExcelNormalizer.normalize_multiple_sources(out_nb, deduplicate=False, invoice_side='out') if out_nb else []
            vat_ret = TaxXmlParser.parse_multiple_vat_returns(xml_ret) if xml_ret else None
            xml_periods = (vat_ret.get('periods_detail') or []) if vat_ret else []

            cov = analyze_period_coverage(
                in_gdt=in_gdt_list,
                in_nb=in_nb_list,
                out_gdt=out_gdt_list,
                out_nb=out_nb_list,
                xml_periods_detail=xml_periods,
                use_declared_period_for_internal=use_decl,
            )
            self.scanned_period_coverage = cov

            def _on_scanned():
                by_src = cov.get("by_source", {})
                common = cov.get("common_periods", [])
                warns = cov.get("mismatch_warnings", [])
                gran_txt = "Quý" if cov.get("granularity") == "quarter" else "Tháng"

                if common:
                    self.btn_pick_common.config(state=tk.NORMAL)
                else:
                    self.btn_pick_common.config(state=tk.DISABLED)

                if warns:
                    status_msg = f"⚠ PHÁT HIỆN LỆCH KỲ! Kỳ chung ({gran_txt}): {', '.join(common) if common else 'Không có kỳ giao nhau'}"
                    self.lbl_period_scan_status.config(text=status_msg, fg="#9C0006")
                else:
                    status_msg = f"✓ Các nguồn khớp kỳ ({gran_txt}): {', '.join(common) if common else 'Chưa có kỳ'}"
                    self.lbl_period_scan_status.config(text=status_msg, fg="#006100")

                detail_lines = [f"Đơn vị kỳ gợi ý: Theo {gran_txt}", ""]
                for s_name, p_list in by_src.items():
                    p_str = ", ".join(p_list) if len(p_list) <= 12 else f"{p_list[0]} .. {p_list[-1]} ({len(p_list)} kỳ)"
                    detail_lines.append(f"• {s_name}: {p_str}")
                detail_lines.append("")
                detail_lines.append(f"► Kỳ giao nhau chung của các nguồn: {', '.join(common) if common else '(Không có kỳ chung)'}")
                if warns:
                    detail_lines.append("")
                    detail_lines.append("CẢNH BÁO LỆCH KỲ:")
                    for w in warns:
                        detail_lines.append(f"  - {w}")

                self._refresh_period_controls()
                self.open_period_picker_dialog(summary_text="\n".join(detail_lines))

            self.root.after(0, _on_scanned)
        except Exception as e:
            err_msg = str(e)
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Lỗi quét kỳ", f"Không thể quét kỳ dữ liệu:\n{m}"))
        finally:
            self.root.after(0, lambda: self.btn_scan_periods.config(state=tk.NORMAL))

    def apply_common_periods(self):
        cov = self.scanned_period_coverage or {}
        common = cov.get("common_periods") or []
        if not common:
            messagebox.showinfo("Chưa có kỳ chung", "Hãy bấm 'Quét kỳ từ dữ liệu' trước để xác định các kỳ giao nhau.")
            return
        self.var_period_mode.set(PERIOD_MODE_LIST)
        self.var_period_list.set(", ".join(common))
        self._refresh_period_controls()
        self.lbl_period_scan_status.config(
            text=f"Đã khóa đối chiếu theo đúng {len(common)} kỳ chung: {', '.join(common[:6])}{'...' if len(common) > 6 else ''}",
            fg="#006100",
        )

    def open_period_picker_dialog(self, summary_text: str = ""):
        cov = self.scanned_period_coverage
        if not cov:
            messagebox.showinfo(
                "Chưa quét kỳ dữ liệu",
                "Vui lòng bấm nút '🔎 Quét kỳ từ dữ liệu' trước để phần mềm tự nhận diện các Tháng / Quý có trong file!"
            )
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Chọn kỳ đối chiếu đúng trọng tâm")
        dlg.geometry("620x500")
        dlg.transient(self.root)
        dlg.grab_set()

        if summary_text:
            box_info = tk.LabelFrame(dlg, text="  Độ phủ kỳ tính thuế theo từng nguồn dữ liệu  ", font=("Segoe UI", 9, "bold"), fg="#1F4E79", padx=8, pady=6)
            box_info.pack(fill=tk.X, padx=10, pady=(10, 6))
            txt_info = tk.Text(box_info, height=7, font=("Consolas", 9), bg="#F8F9FA", wrap=tk.WORD)
            txt_info.insert("1.0", summary_text)
            txt_info.config(state=tk.DISABLED)
            txt_info.pack(fill=tk.X)

        gran_var = tk.StringVar(value=cov.get("granularity", "month"))
        top_bar = tk.Frame(dlg)
        top_bar.pack(fill=tk.X, padx=10, pady=(4, 4))
        tk.Label(top_bar, text="Chọn theo nhóm kỳ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Radiobutton(top_bar, text="Theo Quý (Q1..Q4)", variable=gran_var, value="quarter", command=lambda: _render_checks()).pack(side=tk.LEFT, padx=8)
        tk.Radiobutton(top_bar, text="Theo Tháng (MM/YYYY)", variable=gran_var, value="month", command=lambda: _render_checks()).pack(side=tk.LEFT, padx=4)
        tk.Radiobutton(top_bar, text="Theo Năm", variable=gran_var, value="year", command=lambda: _render_checks()).pack(side=tk.LEFT, padx=4)

        chk_container = tk.LabelFrame(dlg, text="  Tích chọn 1 hoặc nhiều kỳ muốn so sánh  ", font=("Segoe UI", 9, "bold"), fg="#1F4E79", padx=8, pady=6)
        chk_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)

        canvas = tk.Canvas(chk_container, highlightthickness=0)
        sb = ttk.Scrollbar(chk_container, orient=tk.VERTICAL, command=canvas.yview)
        inner = tk.Frame(canvas)
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        check_vars = {}
        common_set = set(cov.get("common_periods") or [])
        existing_selected = {s.strip().upper() for s in self.var_period_list.get().replace(";", ",").split(",") if s.strip()}

        def _render_checks():
            for child in inner.winfo_children():
                child.destroy()
            check_vars.clear()
            g = gran_var.get()
            if g == "quarter":
                items = cov.get("all_quarters") or []
            elif g == "year":
                items = cov.get("all_years") or []
            else:
                items = cov.get("all_months") or []

            for idx, pk in enumerate(items):
                default_on = (pk.upper() in existing_selected) if existing_selected else (pk in common_set)
                v = tk.BooleanVar(value=default_on)
                check_vars[pk] = v
                suffix = "  (kỳ chung)" if pk in common_set else ""
                cb = tk.Checkbutton(
                    inner,
                    text=f"{pk}{suffix}",
                    variable=v,
                    font=("Segoe UI", 9, "bold" if pk in common_set else "normal"),
                    fg="#006100" if pk in common_set else "#333333",
                    anchor="w",
                )
                cb.grid(row=idx // 3, column=idx % 3, sticky="w", padx=10, pady=3)

        _render_checks()

        btn_bar = tk.Frame(dlg)
        btn_bar.pack(fill=tk.X, padx=10, pady=(4, 10))

        def _select_common():
            for pk, v in check_vars.items():
                v.set(pk in common_set)

        def _select_all():
            for v in check_vars.values():
                v.set(True)

        def _clear_all():
            for v in check_vars.values():
                v.set(False)

        def _confirm():
            picked = [pk for pk, v in check_vars.items() if v.get()]
            if not picked:
                messagebox.showwarning("Chưa chọn kỳ", "Vui lòng tích chọn ít nhất 1 kỳ tính thuế!", parent=dlg)
                return
            self.var_period_mode.set(PERIOD_MODE_LIST)
            self.var_period_list.set(", ".join(picked))
            self._refresh_period_controls()
            self.lbl_period_scan_status.config(
                text=f"Đã chọn đối chiếu {len(picked)} kỳ: {', '.join(picked[:6])}{'...' if len(picked) > 6 else ''}",
                fg="#1F4E79",
            )
            dlg.destroy()

        tk.Button(btn_bar, text="Chọn kỳ chung", command=_select_common, bg="#E2EFDA", fg="#385623", font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT, padx=2)
        tk.Button(btn_bar, text="Chọn tất cả", command=_select_all, bg="#E1EBF5", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)
        tk.Button(btn_bar, text="Bỏ chọn", command=_clear_all, bg="#F2F2F2", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)
        tk.Button(btn_bar, text="Hủy", command=dlg.destroy, width=10).pack(side=tk.RIGHT, padx=2)
        tk.Button(btn_bar, text="✓ Áp dụng kỳ đã chọn", command=_confirm, bg="#2E75B6", fg="white", font=("Segoe UI", 9, "bold"), padx=10).pack(side=tk.RIGHT, padx=4)

    def start_reconciliation(self):
        in_gdt = self.var_in_gdt.get().strip()
        in_nb = self.var_in_nb.get().strip()
        out_gdt = self.var_out_gdt.get().strip()
        out_nb = self.var_out_nb.get().strip()
        xml_ret = self.var_xml_return.get().strip()
        
        if not (in_gdt or in_nb or out_gdt or out_nb or xml_ret):
            messagebox.showwarning("Chưa chọn dữ liệu", "Vui lòng chọn ít nhất 1 file/thư mục hóa đơn, bảng kê hoặc tờ khai XML để đối chiếu!")
            return

        try:
            period_filter = self._build_period_filter_from_ui()
        except Exception as e:
            messagebox.showerror("Cấu hình chọn kỳ không hợp lệ", str(e))
            return
            
        self.btn_run.config(state=tk.DISABLED)
        self.btn_open_excel.config(state=tk.DISABLED)
        self.txt_log.delete("1.0", tk.END)
        for row in self.tree.get_children():
            self.tree.delete(row)
            
        threading.Thread(target=self._run_process, args=(period_filter,), daemon=True).start()
        
    def _run_process(self, period_filter: PeriodFilter = None):
        try:
            p_filter = period_filter or PeriodFilter.all_periods()
            self.log("[*] Bắt đầu quy trình kiểm tra đối chiếu số liệu...")
            if p_filter.is_active:
                self.log(f"[*] Phạm vi chọn kỳ đối chiếu: {p_filter.label}")

            in_gdt_list, in_nb_list = [], []
            out_gdt_list, out_nb_list = [], []
            vat_ret = None
            period_warnings = []

            # Đọc XML trước để nếu người dùng chọn 'Tự động khớp kỳ XML' thì chốt kỳ ngay trước khi lọc hóa đơn
            xml_ret = self.var_xml_return.get().strip()
            if xml_ret:
                self.log(f"[*] Phân tích hồ sơ Tờ khai thuế 01/GTGT (XML)...")
                vat_ret = TaxXmlParser.parse_multiple_vat_returns(xml_ret, log_fn=self.log, period_filter=p_filter)
                if vat_ret:
                    self.log(f"   + NNT: {vat_ret['ten_nnt']} | MST: {vat_ret['ma_so_thue']} | Kỳ/Giai đoạn: {vat_ret['ky_tinh_thue']}")
                    period_warnings.extend(vat_ret.get('filter_warnings') or [])
                    if p_filter.mode == 'match_xml':
                        p_filter = p_filter.resolve_with_xml_periods(vat_ret.get('periods_detail') or [])
                        self.log(f"[*] Đã tự động khóa lọc hóa đơn khớp đúng kỳ XML: {p_filter.label}")
                else:
                    self.log("   [!] Không tìm thấy tờ khai XML 01/GTGT hợp lệ nào khớp với kỳ đã chọn.")
                    if p_filter.mode == 'match_xml':
                        p_filter = PeriodFilter.all_periods()
            elif p_filter.mode == 'match_xml':
                self.log("   [!] Chưa chọn Tờ khai XML 01/GTGT -> Chuyển về đối chiếu toàn bộ dữ liệu.")
                p_filter = PeriodFilter.all_periods()
            
            in_gdt = self.var_in_gdt.get().strip()
            if in_gdt:
                files = resolve_input_paths(in_gdt, SUPPORTED_TABULAR_EXTS)
                self.log(f"-> Đang chuẩn hóa HĐĐT Mua vào TCT ({len(files)} file)...")
                in_gdt_list = ExcelNormalizer.normalize_multiple_sources(in_gdt, deduplicate=True, invoice_side='in', log_fn=self.log)
                self.log(f"   => Tổng cộng HĐĐT Mua vào TCT hợp lệ (đã lọc HĐ hủy & quy đổi tỷ giá): {len(in_gdt_list):,} hóa đơn.")
                if p_filter.is_active:
                    in_gdt_list, st = filter_invoices_by_period(in_gdt_list, p_filter, is_internal=False)
                    self.log(f"   => Sau lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ).")
                
            in_nb = self.var_in_nb.get().strip()
            if in_nb:
                files = resolve_input_paths(in_nb, SUPPORTED_TABULAR_EXTS)
                self.log(f"-> Đang chuẩn hóa Bảng kê Mua vào Nội bộ ({len(files)} file)...")
                in_nb_list = ExcelNormalizer.normalize_multiple_sources(in_nb, deduplicate=False, invoice_side='in', log_fn=self.log)
                self.log(f"   => Tổng cộng Bảng kê Mua vào Nội bộ: {len(in_nb_list):,} hóa đơn.")
                if p_filter.is_active:
                    in_nb_list, st = filter_invoices_by_period(in_nb_list, p_filter, is_internal=True)
                    self.log(f"   => Sau lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ).")
                
            out_gdt = self.var_out_gdt.get().strip()
            if out_gdt:
                files = resolve_input_paths(out_gdt, SUPPORTED_TABULAR_EXTS)
                self.log(f"-> Đang chuẩn hóa HĐĐT Bán ra TCT ({len(files)} file)...")
                out_gdt_list = ExcelNormalizer.normalize_multiple_sources(out_gdt, deduplicate=True, invoice_side='out', log_fn=self.log)
                self.log(f"   => Tổng cộng HĐĐT Bán ra TCT hợp lệ (đã lọc HĐ hủy & quy đổi tỷ giá): {len(out_gdt_list):,} hóa đơn.")
                if p_filter.is_active:
                    out_gdt_list, st = filter_invoices_by_period(out_gdt_list, p_filter, is_internal=False)
                    self.log(f"   => Sau lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ).")
                
            out_nb = self.var_out_nb.get().strip()
            if out_nb:
                files = resolve_input_paths(out_nb, SUPPORTED_TABULAR_EXTS)
                self.log(f"-> Đang chuẩn hóa Bảng kê Bán ra Nội bộ ({len(files)} file)...")
                out_nb_list = ExcelNormalizer.normalize_multiple_sources(out_nb, deduplicate=False, invoice_side='out', log_fn=self.log)
                self.log(f"   => Tổng cộng Bảng kê Bán ra Nội bộ: {len(out_nb_list):,} hóa đơn.")
                if p_filter.is_active:
                    out_nb_list, st = filter_invoices_by_period(out_nb_list, p_filter, is_internal=True)
                    self.log(f"   => Sau lọc kỳ [{p_filter.label}]: giữ {st['kept']:,}/{st['total']:,} HĐ (loại {st['excluded']:,} HĐ ngoài kỳ).")

            # Kiểm tra cảnh báo lệch kỳ giữa các nguồn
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
                self.log(f"[!] {w}")
                
            in_rec = None
            if in_gdt_list or in_nb_list:
                self.log("[*] Chạy đối chiếu Mua vào (TCT vs Bảng kê nội bộ)...")
                in_rec = VatReconciler.match_invoices(in_gdt_list, in_nb_list, match_type="Đầu vào")
                s = in_rec['summary']
                self.log(f"   + Khớp 100%: {s['matched_count']:,} HĐ")
                self.log(f"   + Khớp HĐ nhưng lệch tiền: {s['diff_amount_count']:,} HĐ")
                self.log(f"   + Chỉ có trên TCT (bỏ sót kê khai): {s['only_in_gdt_count']:,} HĐ")
                self.log(f"   + Chỉ có ở Nội bộ (nghi vấn khống/hủy): {s['only_in_internal_count']:,} HĐ")
                
            out_rec = None
            if out_gdt_list or out_nb_list:
                self.log("[*] Chạy đối chiếu Bán ra (TCT vs Bảng kê nội bộ)...")
                out_rec = VatReconciler.match_invoices(out_gdt_list, out_nb_list, match_type="Đầu ra")
                s = out_rec['summary']
                self.log(f"   + Khớp 100%: {s['matched_count']:,} HĐ")
                self.log(f"   + Khớp HĐ nhưng lệch tiền: {s['diff_amount_count']:,} HĐ")
                self.log(f"   + Chỉ có trên TCT: {s['only_in_gdt_count']:,} HĐ")
                self.log(f"   + Chỉ có ở Nội bộ: {s['only_in_internal_count']:,} HĐ")
                
            ret_rec = None
            if vat_ret:
                final_in = in_nb_list if in_nb_list else in_gdt_list
                final_out = out_nb_list if out_nb_list else out_gdt_list
                
                ret_rec = VatReconciler.reconcile_with_vat_return(final_in, final_out, vat_ret)
                
                for comp in ret_rec['comparisons']:
                    diff_val = comp['chenh_lech']
                    diff_str = f"{diff_val:+,.0f}" if diff_val != 0 else "0"
                    self.tree.insert("", tk.END, values=(
                        comp['chi_tieu_ma'],
                        comp['ten_chi_tieu'],
                        f"{comp['so_hoa_don']:,.0f}",
                        f"{comp['so_to_khai']:,.0f}",
                        diff_str,
                        comp['danh_gia']
                    ))

            per_period_report = build_per_period_reconciliation(
                in_gdt=in_gdt_list,
                in_nb=in_nb_list,
                out_gdt=out_gdt_list,
                out_nb=out_nb_list,
                vat_return=vat_ret,
                period_filter=p_filter,
            )
            if per_period_report and per_period_report.get('rows'):
                self.log(
                    f"[*] Đã lập bảng Đối chiếu đúng kỳ cho {len(per_period_report['rows'])} kỳ "
                    f"(Số kỳ có lệch/cảnh báo: {per_period_report['mismatch_period_count']})."
                )

            nnt_risk_report = None
            nnt_dir_path = self.var_nnt_dir.get().strip()
            if nnt_dir_path:
                self.log(f"[*] Đang nạp Danh bạ Trạng thái hoạt động NNT để rà soát rủi ro hóa đơn...")
                nnt_sources = [p.strip() for p in nnt_dir_path.split(";") if p.strip()]
                dir_map = load_taxpayer_directory(nnt_sources, log_fn=self.log)
                final_in = in_nb_list if in_nb_list else in_gdt_list
                final_out = out_nb_list if out_nb_list else out_gdt_list
                inv_sides = []
                if final_in:
                    inv_sides.append(("Đầu vào", final_in))
                if final_out:
                    inv_sides.append(("Đầu ra", final_out))
                if inv_sides and dir_map:
                    nnt_risk_report = screen_invoices_against_directory(inv_sides, dir_map)
                    tn = nnt_risk_report["totals"]
                    self.log(
                        f"   => Rà soát {tn['total_invoices']:,} HĐ với {len(dir_map):,} MST danh bạ: "
                        f"Rủi ro cao: {tn['high_risk_count']:,} HĐ | Cảnh báo: {tn['warn_count']:,} HĐ | "
                        f"Ngoài danh bạ/Thiếu MST: {tn['missing_count']:,} HĐ | An toàn: {tn['safe_count']:,} HĐ."
                    )
                elif not dir_map:
                    self.log("   [!] Không đọc được dữ liệu MST nào từ file Danh bạ NNT đã chọn.")
                    
            out_path = self.var_out_file.get().strip()
            self.log(f"[*] Xuất báo cáo Excel chuyên sâu ra: {out_path}...")
            saved = ReconciliationReportExporter.export_report(
                out_path,
                in_rec,
                out_rec,
                ret_rec,
                nnt_risk_report=nnt_risk_report,
                period_scope_label=p_filter.label if p_filter.is_active else None,
                per_period_report=per_period_report,
                period_warnings=period_warnings or None,
            )
            self.last_output_path = os.path.abspath(saved)
            
            self.log(f"\n>>> ĐỐI CHIẾU HOÀN TẤT THÀNH CÔNG!")
            self.log(f"File kết quả: {self.last_output_path}")
            messagebox.showinfo("Thành công", f"Đã hoàn thành đối chiếu!\nBáo cáo đã lưu tại:\n{self.last_output_path}")
            self.btn_open_excel.config(state=tk.NORMAL)
            
        except Exception as e:
            err_msg = str(e)
            self.log(f"\n[!] LỖI TRONG QUÁ TRÌNH XỬ LÝ: {err_msg}")
            messagebox.showerror("Lỗi", f"Đã xảy ra lỗi:\n{err_msg}")
        finally:
            self.btn_run.config(state=tk.NORMAL)
            
    def open_result_file(self):
        if self.last_output_path and os.path.exists(self.last_output_path):
            os.startfile(self.last_output_path)
        else:
            messagebox.showwarning("Chưa có file", "Chưa có file báo cáo kết quả để mở!")

    def _build_rate_audit_tab(self, parent):
        grp_in = tk.LabelFrame(
            parent,
            text="  1. Chọn file / thư mục hóa đơn cần rà soát thuế suất (8 kỳ chính sách 2020 - 2026)  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79",
            padx=10,
            pady=8,
        )
        grp_in.pack(fill=tk.X, pady=(0, 8))

        row1 = tk.Frame(grp_in)
        row1.pack(fill=tk.X, pady=3)
        tk.Label(row1, text="File / Thư mục Excel:", width=20, anchor="w", font=("Segoe UI", 9)).pack(side=tk.LEFT)
        tk.Entry(row1, textvariable=self.var_rate_files, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        def browse_rate_files():
            fns = filedialog.askopenfilenames(
                title="Chọn 1 hoặc nhiều file Excel/CSV hóa đơn",
                filetypes=[("Excel & CSV", "*.xlsx *.xls *.csv"), ("All files", "*.*")],
            )
            if fns:
                self.var_rate_files.set("; ".join(os.path.normpath(f) for f in fns))

        def browse_rate_folder():
            folder = filedialog.askdirectory(title="Chọn thư mục chứa các file hóa đơn / bảng kê")
            if folder:
                self.var_rate_files.set(os.path.normpath(folder))

        tk.Button(row1, text="Chọn File(s)...", command=browse_rate_files, width=13, bg="#E8F1FA", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)
        tk.Button(row1, text="Chọn Thư mục...", command=browse_rate_folder, width=13, bg="#FFF2CC", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)
        tk.Button(row1, text="Xóa", command=lambda: self.var_rate_files.set(""), width=6, bg="#F2F2F2", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)

        row2 = tk.Frame(grp_in)
        row2.pack(fill=tk.X, pady=3)
        tk.Label(row2, text="File Excel kết quả:", width=20, anchor="w", font=("Segoe UI", 9)).pack(side=tk.LEFT)
        tk.Entry(row2, textvariable=self.var_rate_out_file, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        def browse_rate_out():
            fn = filedialog.asksaveasfilename(
                title="Chọn nơi lưu file Excel Sổ tay Kiểm tra Thuế suất",
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
                initialfile="KetQua_RaSoat_ThueSuat_GTGT.xlsx",
            )
            if fn:
                self.var_rate_out_file.set(os.path.normpath(fn))

        tk.Button(row2, text="Đổi vị trí lưu...", command=browse_rate_out, width=15, bg="#E1EBF5", font=("Segoe UI", 8)).pack(side=tk.LEFT, padx=2)

        act_frame = tk.Frame(parent)
        act_frame.pack(fill=tk.X, pady=(0, 8))

        self.btn_rate_run = tk.Button(
            act_frame,
            text="📘 RÀ SOÁT THUẾ SUẤT GTGT & XUẤT CĂN CỨ PHÁP LÝ",
            font=("Segoe UI", 10, "bold"),
            bg="#2E75B6",
            fg="white",
            padx=14,
            pady=6,
            command=self.start_rate_audit,
        )
        self.btn_rate_run.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_rate_open_excel = tk.Button(
            act_frame,
            text="📊 Mở File Excel Kết Quả",
            font=("Segoe UI", 10, "bold"),
            bg="#385623",
            fg="white",
            padx=14,
            pady=6,
            state=tk.DISABLED,
            command=self.open_rate_result_file,
        )
        self.btn_rate_open_excel.pack(side=tk.LEFT, padx=(0, 12))

        self.lbl_rate_status = tk.Label(
            act_frame,
            text="Sẵn sàng kiểm tra 8 kỳ chính sách GTGT (NĐ 15/2022 -> NĐ 174/2025) & Luật 48/2024/QH15",
            font=("Segoe UI", 9, "italic"),
            fg="#1F4E79",
        )
        self.lbl_rate_status.pack(side=tk.LEFT)

        res_frame = tk.LabelFrame(
            parent,
            text="  2. Bảng tổng hợp kết quả kiểm tra thuế suất & chênh lệch tiền thuế  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79",
        )
        res_frame.pack(fill=tk.BOTH, expand=True)

        cols = ("status", "count", "doanh_so", "thue_goc", "chenh_lech")
        self.tree_rate = ttk.Treeview(res_frame, columns=cols, show="headings", height=12)
        self.tree_rate.heading("status", text="Kết quả đối chiếu")
        self.tree_rate.heading("count", text="Số hóa đơn")
        self.tree_rate.heading("doanh_so", text="Tiền hàng chưa thuế (VNĐ)")
        self.tree_rate.heading("thue_goc", text="Tiền thuế gốc (VNĐ)")
        self.tree_rate.heading("chenh_lech", text="Chênh lệch thuế (Gốc - Đúng)")

        self.tree_rate.column("status", width=290, anchor="w")
        self.tree_rate.column("count", width=110, anchor="center")
        self.tree_rate.column("doanh_so", width=200, anchor="e")
        self.tree_rate.column("thue_goc", width=180, anchor="e")
        self.tree_rate.column("chenh_lech", width=200, anchor="e")

        self.tree_rate.tag_configure("rate_err", background="#FFC7CE", foreground="#9C0006")
        self.tree_rate.tag_configure("rate_warn", background="#FFEB9C", foreground="#9C6500")
        self.tree_rate.tag_configure("rate_ok", background="#C6EFCE", foreground="#006100")

        yscroll = ttk.Scrollbar(res_frame, orient=tk.VERTICAL, command=self.tree_rate.yview)
        self.tree_rate.configure(yscrollcommand=yscroll.set)
        self.tree_rate.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0), pady=5)
        yscroll.pack(side=tk.RIGHT, fill=tk.Y, pady=5)

    def start_rate_audit(self):
        raw_paths = self.var_rate_files.get().strip()
        if not raw_paths:
            messagebox.showwarning("Chưa chọn dữ liệu", "Vui lòng chọn ít nhất 1 file hoặc thư mục Excel/CSV cần rà soát thuế suất!")
            return

        sources = [p.strip() for p in raw_paths.split(";") if p.strip()]
        out_path = self.var_rate_out_file.get().strip() or os.path.abspath("KetQua_RaSoat_ThueSuat_GTGT.xlsx")

        self.btn_rate_run.config(state=tk.DISABLED)
        self.btn_rate_open_excel.config(state=tk.DISABLED)
        for row in self.tree_rate.get_children():
            self.tree_rate.delete(row)
        self.lbl_rate_status.config(text="Đang đọc, chuẩn hóa dữ liệu và rà soát thuế suất...")

        t = threading.Thread(target=self._run_rate_audit_thread, args=(sources, out_path), daemon=True)
        t.start()

    def _run_rate_audit_thread(self, sources, out_path):
        try:
            res = audit_excel_sources(sources)
            saved = ReconciliationReportExporter.export_vat_rate_audit_report(res, out_path)
            self.last_rate_output_path = os.path.abspath(saved)

            def update_ui():
                by_status = res.get("summary_by_status", {})
                for st_lbl, st_data in sorted(by_status.items(), key=lambda x: -x[1]["count"]):
                    if st_lbl.startswith("Sai"):
                        tag = "rate_err"
                    elif st_lbl.startswith("Đúng"):
                        tag = "rate_ok"
                    else:
                        tag = "rate_warn"
                    self.tree_rate.insert(
                        "",
                        tk.END,
                        values=(
                            st_lbl,
                            f"{st_data['count']:,}",
                            f"{st_data['doanh_so']:,.0f}",
                            f"{st_data['tien_thue_goc']:,.0f}",
                            f"{st_data['chenh_lech']:,.0f}",
                        ),
                        tags=(tag,),
                    )

                tot = res.get("totals", {})
                self.lbl_rate_status.config(
                    text=(
                        f"Hoàn tất {tot.get('count', 0):,} dòng | "
                        f"Sai: {tot.get('error_count', 0):,} | Cần kiểm tra HĐ: {tot.get('check_count', 0):,} | "
                        f"Chênh lệch: {tot.get('chenh_lech', 0):,.0f} VNĐ"
                    )
                )
                self.btn_rate_open_excel.config(state=tk.NORMAL)
                messagebox.showinfo(
                    "Hoàn tất Rà soát Thuế suất GTGT",
                    f"Đã kiểm tra {tot.get('count', 0):,} dòng hóa đơn!\n"
                    f"- Số dòng sai thuế suất/số học: {tot.get('error_count', 0):,}\n"
                    f"- Số dòng cần kiểm tra lại HĐ gốc: {tot.get('check_count', 0):,}\n"
                    f"- Tổng chênh lệch tiền thuế (Gốc - Đúng): {tot.get('chenh_lech', 0):,.0f} VNĐ\n\n"
                    f"File Excel báo cáo chi tiết đã lưu tại:\n{self.last_rate_output_path}",
                )

            self.root.after(0, update_ui)
        except Exception as e:
            err_msg = str(e)
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Lỗi Rà soát Thuế suất", f"Đã xảy ra lỗi:\n{m}"))
        finally:
            self.root.after(0, lambda: self.btn_rate_run.config(state=tk.NORMAL))

    def open_rate_result_file(self):
        if self.last_rate_output_path and os.path.exists(self.last_rate_output_path):
            os.startfile(self.last_rate_output_path)
        else:
            messagebox.showwarning("Chưa có file", "Chưa có file Excel rà soát thuế suất để mở!")

    def start_main_mst_status_lookup(self):
        raw_text = self.txt_mst_input.get("1.0", tk.END).strip()
        mst_list = MstLookupEngine.extract_msts_from_text(raw_text)
        if not mst_list and self.var_mst_files.get().strip():
            mst_list = MstLookupEngine.extract_msts_from_files(self.var_mst_files.get().strip())
        if not mst_list:
            messagebox.showwarning(
                "Chưa có Mã số thuế",
                "Vui lòng dán danh sách MST hoặc chọn file Excel chứa MST trước!"
            )
            return

        out_path = self.var_mst_out_file.get().strip() or "TRANG_THAI_MST_CHINH.xlsx"
        base, ext = os.path.splitext(out_path)
        if "TRANG_THAI_MST_CHINH" not in base.upper():
            out_path = f"{base}_TRANG_THAI_MST_CHINH{ext or '.xlsx'}"

        self.btn_mst_main_status.config(state=tk.DISABLED)
        self.lbl_mst_status.config(text="Đang lập biểu TRANG_THAI_MST_CHINH (tách riêng khỏi CCCD)...")
        threading.Thread(
            target=self._run_main_mst_status_worker,
            args=(mst_list, out_path),
            daemon=True,
        ).start()

    def _run_main_mst_status_worker(self, mst_list, out_path):
        try:
            def _progress(done, total, mst):
                self.root.after(
                    0,
                    lambda d=done, t=total, m=mst: self.lbl_mst_status.config(
                        text=f"TRANG_THAI_MST_CHINH: {d}/{t} ({m})..."
                    ),
                )

            results, skipped = MstLookupEngine.lookup_main_mst_status_batch(
                mst_list, progress_callback=_progress
            )
            MstLookupEngine.export_main_mst_status_excel(results, out_path, skipped_cccd=skipped)
            self.last_mst_output_path = out_path

            def _done():
                self.btn_mst_open_excel.config(state=tk.NORMAL)
                self.lbl_mst_status.config(
                    text=f"Xong TRANG_THAI_MST_CHINH: {len(results)} MST chính (bỏ qua {len(skipped)} mã CCCD/khác)."
                )
                messagebox.showinfo(
                    "Hoàn tất TRANG_THAI_MST_CHINH",
                    f"Đã lập biểu TRANG_THAI_MST_CHINH độc lập!\n"
                    f"- Số MST chính đã kiểm tra: {len(results)}\n"
                    f"- Số mã CCCD/khác tách riêng: {len(skipped)}\n"
                    f"- File lưu tại: {out_path}",
                )

            self.root.after(0, _done)
        except Exception as e:
            err_msg = str(e)
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Lỗi TRANG_THAI_MST_CHINH", m))
        finally:
            self.root.after(0, lambda: self.btn_mst_main_status.config(state=tk.NORMAL))

    def _build_hddt_tab(self, parent):
        import datetime as _dt

        self.var_hddt_user = tk.StringVar()
        self.var_hddt_pass = tk.StringVar()
        today = _dt.date.today()
        first_day = today.replace(day=1)
        self.var_hddt_from = tk.StringVar(value=first_day.strftime("%d/%m/%Y"))
        self.var_hddt_to = tk.StringVar(value=today.strftime("%d/%m/%Y"))
        self.var_hddt_dir = tk.StringVar(value="purchase")
        self.var_hddt_sco = tk.BooleanVar(value=True)
        self.var_hddt_out = tk.StringVar(value=os.path.join(os.getcwd(), "HDDT_TaiVe.xlsx"))

        grp = tk.LabelFrame(
            parent,
            text="  Tải Hóa đơn Điện tử trực tiếp từ hoadondientu.gdt.gov.vn (OCR Worker cô lập)  ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E79",
            padx=12,
            pady=10,
        )
        grp.pack(fill=tk.X, pady=(0, 8))

        r1 = tk.Frame(grp)
        r1.pack(fill=tk.X, pady=3)
        tk.Label(r1, text="Tài khoản (MST):", width=18, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Entry(r1, textvariable=self.var_hddt_user, width=22, font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(0, 14))
        tk.Label(r1, text="Mật khẩu:", width=10, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Entry(r1, textvariable=self.var_hddt_pass, show="*", width=22, font=("Segoe UI", 9)).pack(side=tk.LEFT)

        r2 = tk.Frame(grp)
        r2.pack(fill=tk.X, pady=3)
        tk.Label(r2, text="Từ ngày (DD/MM/YYYY):", width=18, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Entry(r2, textvariable=self.var_hddt_from, width=14, font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(0, 14))
        tk.Label(r2, text="Đến ngày:", width=10, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Entry(r2, textvariable=self.var_hddt_to, width=14, font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(0, 14))

        tk.Radiobutton(r2, text="Mua vào", variable=self.var_hddt_dir, value="purchase").pack(side=tk.LEFT, padx=4)
        tk.Radiobutton(r2, text="Bán ra", variable=self.var_hddt_dir, value="sold").pack(side=tk.LEFT, padx=4)
        tk.Checkbutton(r2, text="Bao gồm HĐĐT Máy tính tiền (MTT)", variable=self.var_hddt_sco).pack(side=tk.LEFT, padx=8)

        r3 = tk.Frame(grp)
        r3.pack(fill=tk.X, pady=3)
        tk.Label(r3, text="File Excel lưu kết quả:", width=18, anchor="w", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Entry(r3, textvariable=self.var_hddt_out, font=("Segoe UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        def _browse_hddt_out():
            fn = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
            if fn:
                self.var_hddt_out.set(os.path.normpath(fn))

        tk.Button(r3, text="Chọn file...", command=_browse_hddt_out, width=12, bg="#E1EBF5").pack(side=tk.LEFT)

        btn_row = tk.Frame(parent)
        btn_row.pack(fill=tk.X, pady=(0, 6))
        self.btn_hddt_run = tk.Button(
            btn_row,
            text="⬇️ ĐĂNG NHẬP & TẢI HÓA ĐƠN ĐIỆN TỬ (OCR TỰ ĐỘNG)",
            font=("Segoe UI", 10, "bold"),
            bg="#1F4E79",
            fg="white",
            padx=14,
            pady=6,
            command=self._start_hddt_download,
        )
        self.btn_hddt_run.pack(side=tk.LEFT)

        log_grp = tk.LabelFrame(parent, text="  Nhật ký tải HĐĐT & Giải CAPTCHA  ", font=("Segoe UI", 9, "bold"), padx=8, pady=6)
        log_grp.pack(fill=tk.BOTH, expand=True)
        self.txt_hddt_log = tk.Text(log_grp, height=16, font=("Consolas", 9), state=tk.DISABLED)
        self.txt_hddt_log.pack(fill=tk.BOTH, expand=True)

    def _append_hddt_log(self, msg: str):
        def _do():
            self.txt_hddt_log.config(state=tk.NORMAL)
            self.txt_hddt_log.insert(tk.END, msg + "\n")
            self.txt_hddt_log.see(tk.END)
            self.txt_hddt_log.config(state=tk.DISABLED)

        self.root.after(0, _do)

    def _start_hddt_download(self):
        import datetime as _dt

        user = self.var_hddt_user.get().strip()
        pwd = self.var_hddt_pass.get()
        if not user or not pwd:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập Tên đăng nhập (MST) và Mật khẩu Cổng HĐĐT.")
            return
        try:
            d1 = _dt.datetime.strptime(self.var_hddt_from.get().strip(), "%d/%m/%Y").date()
            d2 = _dt.datetime.strptime(self.var_hddt_to.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            messagebox.showerror("Sai định dạng ngày", "Vui lòng nhập ngày theo định dạng DD/MM/YYYY.")
            return

        direction = self.var_hddt_dir.get()
        include_sco = bool(self.var_hddt_sco.get())
        out_path = self.var_hddt_out.get().strip() or "HDDT_TaiVe.xlsx"

        self.btn_hddt_run.config(state=tk.DISABLED)
        self._append_hddt_log(f"=== Bắt đầu tải HĐĐT ({direction}) từ {d1:%d/%m/%Y} đến {d2:%d/%m/%Y} ===")
        threading.Thread(
            target=self._run_hddt_download_worker,
            args=(user, pwd, direction, d1, d2, include_sco, out_path),
            daemon=True,
        ).start()

    def _run_hddt_download_worker(self, user, pwd, direction, d1, d2, include_sco, out_path):
        from hddt_downloader import HddtDownloader

        dl = HddtDownloader()
        try:
            dl.login(user, pwd, on_log=self._append_hddt_log)
            rows = dl.download_invoices(direction, d1, d2, include_sco=include_sco, on_log=self._append_hddt_log)
            dl.export_to_excel(rows, out_path)
            self._append_hddt_log(f"[+] Đã xuất {len(rows)} hóa đơn ra file: {out_path}")
            self.root.after(
                0,
                lambda: messagebox.showinfo(
                    "Tải HĐĐT hoàn tất",
                    f"Đã tải {len(rows):,} hóa đơn và lưu tại:\n{out_path}",
                ),
            )
        except Exception as e:
            err_msg = str(e)
            self._append_hddt_log(f"[LỖI] {err_msg}")
            self.root.after(0, lambda m=err_msg: messagebox.showerror("Lỗi tải HĐĐT", m))
        finally:
            try:
                dl.ocr_client.close()
            except Exception:
                pass
            self.root.after(0, lambda: self.btn_hddt_run.config(state=tk.NORMAL))


def main():
    root = tk.Tk()
    app = VatReconcilerApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
