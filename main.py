import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
import os
import sys

# Check if Excel COM is available
try:
    import win32com.client
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False
    print("⚠️ Cảnh báo: pywin32 chưa được cài đặt. Một số chức năng sẽ bị hạn chế.")


class ExcelOptimizerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Công cụ Tối ưu Excel - Giảm Power Usage")
        self.root.geometry("950x750")
        self.root.resizable(True, True)
        
        self.file_path = None
        self. workbook = None
        self. analysis_results = {}
        self.fix_vars = {}
        self.excel_app = None
        
        self. setup_ui()
    
    def setup_ui(self):
        # Header
        header = tk.Frame(self.root, bg="#2c3e50", height=70)
        header.pack(fill=tk.X)
        
        title = tk.Label(header, text="⚡ Công cụ Tối ưu Excel - Giảm Power Usage", 
                        font=("Arial", 18, "bold"), bg="#2c3e50", fg="white")
        title.pack(pady=10)
        
        subtitle = tk.Label(header, text="🔧 Giữ nguyên:  Công thức, Hình ảnh, Charts", 
                           font=("Arial", 9), bg="#2c3e50", fg="#ecf0f1")
        subtitle.pack(pady=2)
        
        # File Import Section
        import_frame = tk.LabelFrame(self.root, text="📂 Nhập File Excel", 
                                    font=("Arial", 12, "bold"), padx=20, pady=15)
        import_frame.pack(fill=tk.X, padx=20, pady=10)
        
        self.file_label = tk.Label(import_frame, text="Chưa chọn file", 
                                   fg="gray", font=("Arial", 10))
        self.file_label.pack(side=tk.LEFT, padx=10)
        
        import_btn = tk.Button(import_frame, text="📁 Chọn File Excel", 
                              command=self.import_file, bg="#3498db", fg="white",
                              font=("Arial", 10, "bold"), padx=20, pady=8)
        import_btn.pack(side=tk.RIGHT, padx=10)
        
        # Analyze Button
        analyze_btn = tk. Button(self.root, text="🔍 PHÂN TÍCH FILE", 
                               command=self.analyze_file, bg="#27ae60", fg="white",
                               font=("Arial", 12, "bold"), padx=30, pady=10)
        analyze_btn.pack(pady=10)
        
        # Results Section
        results_frame = tk.LabelFrame(self.root, text="📊 Kết quả Phân tích", 
                                     font=("Arial", 12, "bold"), padx=20, pady=15)
        results_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # Scrollable frame
        canvas = tk.Canvas(results_frame)
        scrollbar = ttk.Scrollbar(results_frame, orient="vertical", command=canvas.yview)
        self.scrollable_frame = tk. Frame(canvas)
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar. set)
        
        canvas. pack(side=tk.LEFT, fill=tk. BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk. Y)
        
        self.results_container = self.scrollable_frame
        
        # Action Buttons
        action_frame = tk.Frame(self.root)
        action_frame.pack(fill=tk.X, padx=20, pady=10)
        
        fix_btn = tk.Button(action_frame, text="🔧 XỬ LÝ CÁC VẤN ĐỀ ĐÃ CHỌN", 
                           command=self.fix_issues, bg="#e67e22", fg="white",
                           font=("Arial", 12, "bold"), padx=30, pady=10)
        fix_btn.pack(side=tk.LEFT, padx=10)
        
        save_btn = tk.Button(action_frame, text="💾 LƯU FILE ĐÃ TỐI ƯU", 
                            command=self.save_file, bg="#9b59b6", fg="white",
                            font=("Arial", 12, "bold"), padx=30, pady=10)
        save_btn.pack(side=tk.RIGHT, padx=10)
        
        # Status Bar
        self.status_bar = tk.Label(self.root, text="Sẵn sàng", bd=1, relief=tk. SUNKEN, 
                                  anchor=tk. W, bg="#ecf0f1", font=("Arial", 9))
        self.status_bar.pack(side=tk. BOTTOM, fill=tk.X)
    
    def import_file(self):
        file_path = filedialog.askopenfilename(
            title="Chọn File Excel",
            filetypes=[("File Excel", "*.xlsx *.xlsm *.xls *.xlsb"), ("Tất cả file", "*.*")]
        )
        
        if file_path: 
            self.file_path = file_path
            self.file_label.config(text=os.path.basename(file_path), fg="black")
            self.status_bar.config(text=f"Đã tải file: {file_path}")
            
            # Clear previous results
            for widget in self.results_container.winfo_children():
                widget.destroy()
            self.analysis_results = {}
            self.fix_vars = {}
    
    def analyze_file(self):
        if not self.file_path:
            messagebox. showerror("Lỗi", "Vui lòng chọn file Excel trước!")
            return

        
        self.status_bar.config(text="Đang phân tích file...")
        self.root.update()
        
        try:
            # Use openpyxl for analysis
            self.workbook = openpyxl. load_workbook(self.file_path, data_only=False)
            self.analysis_results = self.perform_analysis()
            self.display_results()
            self.status_bar.config(text="Phân tích hoàn tất!")
        except Exception as e:
            messagebox. showerror("Lỗi", f"Không thể phân tích file: {str(e)}")
            self.status_bar.config(text="Phân tích thất bại!")
    
    def perform_analysis(self):
        results = {}
        
        # 1. Volatile functions - CHỈ BÁO CÁO
        volatile_count = self.check_volatile_functions()
        results['volatile_functions'] = {
            'count': volatile_count,
            'severity': 'high' if volatile_count > 10 else 'medium' if volatile_count > 0 else 'low',
            'description': f"⚠️ Phát hiện {volatile_count} công thức động (NOW, TODAY, RAND.. .) - CHỈ BÁO CÁO",
            'impact': '⚡⚡⚡ CPU cao - Tính toán liên tục (KHÔNG thể tự động fix)',
            'fixable': False
        }
        
        # 2. Complex formulas - CHỈ BÁO CÁO
        complex_formulas = self.check_complex_formulas()
        results['complex_formulas'] = {
            'count': complex_formulas,
            'severity': 'medium' if complex_formulas > 100 else 'low',
            'description': f"📊 Phát hiện {complex_formulas} công thức phức tạp - CHỈ BÁO CÁO",
            'impact': '⚡⚡ CPU cao - Cân nhắc đơn giản hóa thủ công',
            'fixable': False
        }
        
        # 3. Conditional formatting - CÓ THỂ XỬ LÝ
        cf_rules = self.check_conditional_formatting()
        results['conditional_formatting'] = {
            'count':  cf_rules,
            'severity': 'high' if cf_rules > 20 else 'medium' if cf_rules > 10 else 'low',
            'description':  f"Phát hiện {cf_rules} quy tắc định dạng có điều kiện",
            'impact': '⚡⚡ CPU/RAM cao - Kiểm tra liên tục',
            'fixable': True
        }
        
        # 4. Used range - CÓ THỂ XỬ LÝ
        unused_area = self.check_used_range()
        results['used_range'] = {
            'count': unused_area,
            'severity': 'high' if unused_area > 50 else 'medium' if unused_area > 20 else 'low',
            'description':  f"Khoảng {unused_area}% vùng định dạng không sử dụng",
            'impact': '💾 Tăng dung lượng file & RAM',
            'fixable': True
        }
        
        # 5. Images and Charts - CHỈ BÁO CÁO
        total_objects = self.check_objects()
        results['objects_info'] = {
            'count':  total_objects,
            'severity': 'low',
            'description': f"📊 Phát hiện {total_objects} hình ảnh/charts - ĐƯỢC GIỮ NGUYÊN",
            'impact': '💾 Tăng dung lượng file (nhưng cần thiết)',
            'fixable':  False
        }
        
        # 6. Named ranges - CÓ THỂ XỬ LÝ (NHƯNG RỦI RO)
        named_ranges = self.check_named_ranges()
        results['named_ranges'] = {
            'count': named_ranges,
            'severity': 'low',
            'description': f"⚠️ Phát hiện {named_ranges} vùng có tên - Xóa có thể phá công thức! ",
            'impact': '⚡ Nhỏ - Cẩn thận khi xóa',
            'fixable': True
        }
        
        # 7. Total formulas - CHỈ BÁO CÁO
        total_formulas = self.count_total_formulas()
        results['total_formulas'] = {
            'count': total_formulas,
            'severity':  'medium' if total_formulas > 1000 else 'low',
            'description': f"📊 Tổng số công thức: {total_formulas} - ĐƯỢC GIỮ NGUYÊN",
            'impact': '⚡ Tùy loại công thức',
            'fixable': False
        }
        
        # 8. File format - CÓ THỂ XỬ LÝ
        file_ext = os.path.splitext(self. file_path)[1]
        results['file_format'] = {
            'count': 1 if file_ext != '.xlsb' else 0,
            'severity': 'medium' if file_ext != '.xlsb' else 'low',
            'description': f"Định dạng hiện tại: {file_ext} (khuyến nghị . xlsb - nhanh hơn 50-75%)",
            'impact': '⚡💾 Chậm hơn khi mở/lưu, file lớn hơn',
            'fixable': True
        }
        
        # 9. Calculation mode - HƯỚNG DẪN
        results['calculation_mode'] = {
            'count': 1,
            'severity': 'high',
            'description': f"💡 Khuyến nghị:  Chuyển Calculation sang Manual (Formulas → Calculation Options)",
            'impact': '⚡⚡⚡ Giảm CPU đáng kể - Excel chỉ tính khi nhấn F9',
            'fixable':  False
        }
        
        return results
    
    def check_volatile_functions(self):
        volatile_functions = ['NOW()', 'TODAY()', 'RAND()', 'RANDBETWEEN(', 'OFFSET(', 'INDIRECT(', 'INFO(']
        count = 0
        
        for sheet in self.workbook.worksheets:
            for row in sheet.iter_rows():
                for cell in row: 
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        formula_upper = cell.value.upper()
                        if any(vf in formula_upper for vf in volatile_functions):
                            count += 1
        return count
    
    def check_complex_formulas(self):
        count = 0
        for sheet in self.workbook.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell. value, str) and cell.value.startswith('='):
                        if cell.value.count('(') > 3 or ('{' in cell.value and '}' in cell.value):
                            count += 1
        return count
    
    def check_conditional_formatting(self):
        count = 0
        for sheet in self.workbook.worksheets:
            if hasattr(sheet, 'conditional_formatting'):
                count += len(sheet.conditional_formatting._cf_rules)
        return count
    
    def check_used_range(self):
        total_unused_percent = 0
        sheet_count = 0
        
        for sheet in self.workbook.worksheets:
            if sheet.max_row > 0 and sheet.max_column > 0:
                data_cells = 0
                total_cells = sheet.max_row * sheet.max_column
                
                for row in sheet.iter_rows(max_row=min(sheet.max_row, 1000)):
                    for cell in row:
                        if cell.value is not None or cell.has_style:
                            data_cells += 1
                
                if total_cells > 0:
                    unused = max(0, 100 - (data_cells / min(total_cells, 1000 * sheet.max_column) * 100))
                    total_unused_percent += unused
                    sheet_count += 1
        
        return int(total_unused_percent / sheet_count) if sheet_count > 0 else 0
    
    def check_objects(self):
        """Count images and charts - KHÔNG XÓA"""
        count = 0
        for sheet in self.workbook.worksheets:
            if hasattr(sheet, '_images'):
                count += len(sheet._images)
            if hasattr(sheet, '_charts'):
                count += len(sheet._charts)
        return count
    
    def check_named_ranges(self):
        try:
            if hasattr(self.workbook, 'defined_names'):
                return len(list(self.workbook.defined_names))
            return 0
        except:
            return 0
    
    def count_total_formulas(self):
        count = 0
        for sheet in self.workbook.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell. value and isinstance(cell.value, str) and cell.value.startswith('='):
                        count += 1
        return count
    
    def display_results(self):
        for widget in self.results_container.winfo_children():
            widget. destroy()
        
        self.fix_vars = {}
        severity_labels = {'high': 'CAO', 'medium': 'TRUNG BÌNH', 'low': 'THẤP'}
        
        for issue_key, issue_data in self.analysis_results.items():
            if issue_data['count'] > 0 or issue_data['severity'] != 'low':
                frame = tk.Frame(self.results_container, relief=tk.RAISED, borderwidth=1, padx=10, pady=10)
                frame.pack(fill=tk.X, padx=5, pady=5)
                
                severity_colors = {'high': '#e74c3c', 'medium': '#f39c12', 'low': '#95a5a6'}
                severity_bg = severity_colors.get(issue_data['severity'], '#95a5a6')
                
                # Top row
                top_row = tk.Frame(frame)
                top_row.pack(fill=tk.X)
                
                # Checkbox
                var = tk.BooleanVar(value=issue_data. get('fixable', True) and issue_data['severity'] in ['high', 'medium'])
                self.fix_vars[issue_key] = var
                
                cb_state = tk. NORMAL if issue_data. get('fixable', True) else tk.DISABLED
                cb = tk.Checkbutton(top_row, variable=var, font=("Arial", 10), state=cb_state)
                cb.pack(side=tk.LEFT, padx=5)
                
                # Severity
                severity_text = severity_labels.get(issue_data['severity'], issue_data['severity']. upper())
                severity_label = tk.Label(top_row, text=severity_text, 
                                         bg=severity_bg, fg="white", 
                                         font=("Arial", 8, "bold"), padx=8, pady=2)
                severity_label.pack(side=tk.LEFT, padx=5)
                
                # Fixable indicator
                if not issue_data.get('fixable', True):
                    fixable_label = tk.Label(top_row, text="CHỈ BÁO CÁO", 
                                            bg="#95a5a6", fg="white",
                                            font=("Arial", 8, "bold"), padx=8, pady=2)
                    fixable_label.pack(side=tk.LEFT, padx=5)
                
                # Count
                if issue_data['count'] > 0:
                    count_label = tk.Label(top_row, text=str(issue_data['count']), 
                                          bg="#3498db", fg="white", 
                                          font=("Arial", 10, "bold"), padx=10, pady=2)
                    count_label. pack(side=tk.RIGHT, padx=5)
                
                # Description
                desc_label = tk. Label(frame, text=issue_data['description'], 
                                     font=("Arial", 10, "bold"), anchor=tk.W)
                desc_label.pack(fill=tk.X, padx=30, pady=(5, 2))
                
                # Impact
                impact_label = tk.Label(frame, text=f"Tác động: {issue_data. get('impact', 'N/A')}", 
                                       font=("Arial", 9), fg="#7f8c8d", anchor=tk.W)
                impact_label.pack(fill=tk. X, padx=30, pady=(0, 5))
    
    def fix_issues(self):
        if not self.workbook:
            messagebox.showerror("Lỗi", "Vui lòng phân tích file trước!")
            return
        
        selected_fixes = [key for key, var in self.fix_vars.items() if var.get() and self.analysis_results[key]. get('fixable', True)]
        
        if not selected_fixes:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn ít nhất một vấn đề có thể xử lý!")
            return
        
        # Show what will be fixed
        fix_list = "\n".join([f"✅ {self.analysis_results[key]['description']}" for key in selected_fixes])
        confirm = messagebox.askyesno(
            "Xác nhận xử lý", 
            f"Sẽ xử lý các vấn đề sau:\n\n{fix_list}\n\n"
            "✅ GIỮ NGUYÊN:  Công thức, Hình ảnh, Charts\n\n"
            "Tiếp tục?"
        )
        
        if not confirm:
            return
        
        self.status_bar.config(text="Đang áp dụng các bản sửa...")
        self.root.update()
        
        try:
            # Close openpyxl workbook
            if self.workbook:
                self. workbook.close()
            
            # Use Excel COM
            self.fix_with_excel(selected_fixes)
            
            self.status_bar.config(text="Đã áp dụng các bản sửa thành công!")
            messagebox. showinfo("Thành công", f"✅ Đã xử lý {len(selected_fixes)} vấn đề.\n\n💡 Công thức, Hình ảnh, Charts được GIỮ NGUYÊN!")
            
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể áp dụng các bản sửa: {str(e)}")
            self.status_bar.config(text="Xử lý thất bại!")
    
    def fix_with_excel(self, selected_fixes):
        """Use Excel COM to fix issues"""
        try:
            # Start Excel
            self.excel_app = win32com.client.Dispatch("Excel.Application")
            self.excel_app.Visible = False
            self.excel_app.DisplayAlerts = False
            
            # Open workbook
            wb = self.excel_app.Workbooks.Open(os.path.abspath(self.file_path))
            
            for fix_key in selected_fixes:
                self.status_bar.config(text=f"Đang xử lý: {fix_key}...")
                self.root.update()
                
                if fix_key == 'conditional_formatting':
                    self. excel_remove_conditional_formatting(wb)
                elif fix_key == 'used_range':
                    self.excel_fix_used_range(wb)
                elif fix_key == 'named_ranges':
                    confirm = messagebox.askyesno(
                        "⚠️ Cảnh báo",
                        "Xóa Named Ranges có thể phá vỡ công thức đang dùng chúng!\n\nVẫn tiếp tục?"
                    )
                    if confirm:
                        self.excel_remove_named_ranges(wb)
            
            # Save changes
            wb.Save()
            wb.Close(SaveChanges=True)
            
        finally:
            if self.excel_app:
                self.excel_app.Quit()
                self.excel_app = None
    
    def excel_remove_conditional_formatting(self, wb):
        """Remove all conditional formatting"""
        for ws in wb.Worksheets:
            try:
                ws. Cells.FormatConditions.Delete()
                print(f"✅ Đã xóa Conditional Formatting: {ws.Name}")
            except Exception as e:
                print(f"❌ Lỗi xóa CF sheet {ws.Name}: {e}")
    
    def excel_fix_used_range(self, wb):
        """XÓA HÀNG/CỘT TRỐNG - PHIÊN BẢN TỐI ƯU"""
        for ws in wb.Worksheets:
            try:
                sheet_name = ws.Name
                self.status_bar.config(text=f"Đang xử lý: {sheet_name}...")
                self.root.update()
                
                print(f"\n{'='*60}")
                print(f"🔧 Xử lý sheet: {sheet_name}")
                
                # Bước 1: Tìm vùng có DATA thực sự
                last_row = 1
                last_col = 1
                
                # Tìm cells có constants
                try:
                    const_range = ws.Cells. SpecialCells(2)  # xlCellTypeConstants
                    if const_range:
                        # Tìm row/col max
                        for cell in const_range:
                            if cell.Value is not None and str(cell.Value).strip() != "":
                                if cell.Row > last_row:
                                    last_row = cell.Row
                                if cell.Column > last_col:
                                    last_col = cell.Column
                except:
                    pass
                
                # Tìm cells có formulas
                try: 
                    formula_range = ws. Cells.SpecialCells(-4123)  # xlCellTypeFormulas
                    if formula_range:
                        for cell in formula_range:
                            if cell.Row > last_row:
                                last_row = cell.Row
                            if cell.Column > last_col:
                                last_col = cell.Column
                except:
                    pass
                
                # Lấy UsedRange hiện tại
                used_range = ws.UsedRange
                current_last_row = used_range. Rows. Count
                current_last_col = used_range.Columns. Count
                
                print(f"   UsedRange hiện tại: {current_last_row} hàng x {current_last_col} cột")
                print(f"   Data thực sự: {last_row} hàng x {last_col} cột")
                
                # Bước 2: XÓA HÀNG TRỐNG
                if current_last_row > last_row + 5: 
                    rows_to_delete = current_last_row - last_row - 5
                    print(f"   🗑️ Cần xóa {rows_to_delete} hàng trống...")
                    
                    delete_from = last_row + 6
                    
                    # Xóa theo batch
                    batch_size = 5000
                    deleted_total = 0
                    
                    while delete_from <= current_last_row:
                        try:
                            batch_end = min(delete_from + batch_size - 1, current_last_row)
                            actual_batch = batch_end - delete_from + 1
                            
                            # Xóa batch
                            ws.Range(f"{delete_from}:{batch_end}").EntireRow.Delete()
                            
                            deleted_total += actual_batch
                            current_last_row -= actual_batch
                            
                            print(f"      Đã xóa {deleted_total}/{rows_to_delete} hàng")
                            
                            self.status_bar.config(text=f"Xóa hàng {sheet_name}:  {deleted_total}/{rows_to_delete}")
                            self.root.update()
                            
                        except Exception as e: 
                            print(f"      ⚠️ Lỗi xóa batch: {e}")
                            break
                    
                    print(f"   ✅ Đã xóa {deleted_total} hàng")
                
                # Bước 3: XÓA CỘT TRỐNG
                if current_last_col > last_col + 3:
                    cols_to_delete = current_last_col - last_col - 3
                    print(f"   🗑️ Cần xóa {cols_to_delete} cột trống...")
                    
                    delete_from_col = last_col + 4
                    
                    # Xóa theo batch 50 cột
                    batch_size = 50
                    deleted_total = 0
                    
                    while delete_from_col <= current_last_col:
                        try:
                            batch_end = min(delete_from_col + batch_size - 1, current_last_col)
                            actual_batch = batch_end - delete_from_col + 1
                            
                            start_letter = self.col_number_to_letter(delete_from_col)
                            end_letter = self.col_number_to_letter(batch_end)
                            
                            ws.Range(f"{start_letter}:{end_letter}").EntireColumn.Delete()
                            
                            deleted_total += actual_batch
                            current_last_col -= actual_batch
                            
                            print(f"      Đã xóa {deleted_total}/{cols_to_delete} cột")
                            
                        except Exception as e:
                            print(f"      ⚠️ Lỗi xóa cột: {e}")
                            break
                    
                    print(f"   ✅ Đã xóa {deleted_total} cột")
                
                # Bước 4: XÓA FORMAT Ô TRỐNG
                try:
                    print(f"   🧹 Đang xóa format ô trống...")
                    ws.Cells. SpecialCells(4).ClearFormats()  # xlCellTypeBlanks = 4
                    print(f"   ✅ Đã xóa format ô trống")
                except: 
                    print(f"   ℹ️ Không có ô trống hoặc đã sạch")
                
                print(f"✅ Hoàn tất:  {sheet_name}")
                print(f"   Kết quả:  {ws.UsedRange. Rows.Count} hàng x {ws.UsedRange. Columns.Count} cột")
                
            except Exception as e: 
                print(f"❌ Lỗi sheet {ws.Name}: {e}")
                import traceback
                traceback.print_exc()
    
    def excel_remove_named_ranges(self, wb):
        """Remove all named ranges"""
        try:
            count = wb.Names.Count
            print(f"🗑️ Đang xóa {count} Named Ranges...")
            
            while wb.Names.Count > 0:
                wb.Names(1).Delete()
            
            print(f"✅ Đã xóa tất cả Named Ranges")
        except Exception as e:
            print(f"❌ Lỗi xóa Named Ranges: {e}")
    
    def col_number_to_letter(self, n):
        """Convert column number to letter"""
        string = ""
        while n > 0:
            n, remainder = divmod(n - 1, 26)
            string = chr(65 + remainder) + string
        return string
    
    def save_file(self):
        if not self.file_path:
            messagebox.showerror("Lỗi", "Không có file để lưu!")
            return
        
        # Ask for format
        save_format = messagebox.askyesnocancel(
            "Chọn định dạng",
            "Lưu dưới dạng .xlsb (Binary - Nhanh & Nhẹ hơn 50-75%)?\n\n"
            "✅ Yes = .xlsb (Khuyến nghị - GIỮ NGUYÊN mọi thứ)\n"
            "❌ No = .xlsx (Tương thích tốt hơn)\n"
            "⛔ Cancel = Hủy"
        )
        
        if save_format is None:  # Cancel
            return
        
        ext = ".xlsb" if save_format else ".xlsx"
        default_name = os.path.splitext(os.path.basename(self.file_path))[0] + f"_optimized{ext}"
        
        file_types = [
            ("Excel Binary Workbook", "*.xlsb"),
            ("Excel Workbook", "*.xlsx"),
            ("Excel Macro-Enabled", "*.xlsm"),
            ("Tất cả file", "*.*")
        ]
        
        save_path = filedialog.asksaveasfilename(
            title="Lưu File Đã Tối Ưu",
            defaultextension=ext,
            initialfile=default_name,
            filetypes=file_types
        )
        
        if save_path:
            excel_app = None
            wb = None
            try: 
                self.status_bar.config(text="Đang lưu file...")
                self.root.update()
                
                # Use Excel to save
                excel_app = win32com.client.Dispatch("Excel.Application")
                excel_app.Visible = False
                excel_app.DisplayAlerts = False
                
                wb = excel_app.Workbooks.Open(os.path.abspath(self.file_path))
                
                # Determine file format
                if save_path.endswith('.xlsb'):
                    file_format = 50  # xlExcel12 (Excel Binary Workbook)
                elif save_path.endswith('.xlsm'):
                    file_format = 52  # xlOpenXMLWorkbookMacroEnabled
                else:
                    file_format = 51  # xlOpenXMLWorkbook (.xlsx)
                
                wb.SaveAs(os.path.abspath(save_path), FileFormat=file_format)
                
                # Get file sizes before closing
                original_size = os.path.getsize(self.file_path) / 1024 / 1024
                new_size = os.path.getsize(save_path) / 1024 / 1024
                reduction = ((original_size - new_size) / original_size * 100) if original_size > 0 else 0
                
                # Close workbook
                wb.Close(SaveChanges=False)
                wb = None
                
                # Quit Excel
                excel_app.Quit()
                excel_app = None
                
                self.status_bar.config(text=f"Đã lưu file: {save_path}")
                messagebox.showinfo(
                    "Thành công", 
                    f"✅ Đã lưu file thành công!\n\n"
                    f"📁 Vị trí: {save_path}\n"
                    f"📊 Kích thước gốc: {original_size:.2f} MB\n"
                    f"📊 Kích thước mới: {new_size:.2f} MB\n"
                    f"📉 Giảm: {reduction:.1f}%\n\n"
                    f"✅ GIỮ NGUYÊN: Công thức, Hình ảnh, Charts!"
                )
                
            except Exception as e:
                error_msg = str(e)
                print(f"❌ Lỗi khi lưu: {error_msg}")
                
                # Check if file was actually saved
                if save_path and os.path.exists(save_path):
                    # File saved successfully despite error
                    try:
                        original_size = os.path.getsize(self.file_path) / 1024 / 1024
                        new_size = os.path.getsize(save_path) / 1024 / 1024
                        reduction = ((original_size - new_size) / original_size * 100) if original_size > 0 else 0
                        
                        self.status_bar.config(text=f"Đã lưu file: {save_path}")
                        messagebox.showinfo(
                            "Thành công", 
                            f"✅ File đã được lưu thành công!\n\n"
                            f"📁 Vị trí: {save_path}\n"
                            f"📊 Kích thước gốc: {original_size:.2f} MB\n"
                            f"📊 Kích thước mới: {new_size:.2f} MB\n"
                            f"📉 Giảm: {reduction:.1f}%\n\n"
                            f"✅ GIỮ NGUYÊN: Công thức, Hình ảnh, Charts!"
                        )
                    except:
                        messagebox.showinfo("Thành công", f"✅ File đã được lưu tại:\n{save_path}")
                else:
                    messagebox.showerror("Lỗi", f"Không thể lưu file:\n{error_msg}")
                    self.status_bar.config(text="Lưu file thất bại!")
            finally:
                # Cleanup Excel COM objects
                try:
                    if wb:
                        wb.Close(SaveChanges=False)
                except:
                    pass
                try:
                    if excel_app:
                        excel_app.Quit()
                except:
                    pass

def main():
    if not EXCEL_AVAILABLE:
        print("❌ Cần cài đặt pywin32!")
        print("\nChạy lệnh: pip install pywin32")
        input("\nNhấn Enter để thoát...")
        return
    
    root = tk.Tk()
    app = ExcelOptimizerGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()