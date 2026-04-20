import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
import random
import pandas as pd
from datetime import datetime, timedelta, date

class ShiftScheduler:
    def __init__(self, root):
        self.root = root
        self.root.title("Hệ Thống Phân Ca Tự Động & Excel")
        self.root.geometry("1250x900")
        
        self.name_entries = []
        self.manual_events = {} 

        # --- 1. Khung nhập liệu chính ---
        # --- FRAME 1: Cấu hình thông tin (Số NV, Ngày tháng, Excel) ---
        self.config_frame = tk.Frame(self.root, padx=15, pady=10)
        self.config_frame.pack(fill="x")

        # Hàng 0 của config_frame: Các ô nhập liệu
        tk.Label(self.config_frame, text="Số nhân viên:", font=('Arial', 10)).grid(row=0, column=0, sticky="w", pady=5)
        self.entry_staff = tk.Entry(self.config_frame, width=8, font=('Arial', 10))
        self.entry_staff.grid(row=0, column=1, padx=5, sticky="w")
        self.entry_staff.insert(0, "4")

        tk.Label(self.config_frame, text="Bắt đầu:", font=('Arial', 10)).grid(row=0, column=2, padx=10, sticky="w")
        self.entry_start = tk.Entry(self.config_frame, width=12, font=('Arial', 10))
        self.entry_start.grid(row=0, column=3, padx=5, sticky="w")
        self.entry_start.insert(0, "21/04/2026")

        tk.Label(self.config_frame, text="Kết thúc:", font=('Arial', 10)).grid(row=0, column=4, padx=10, sticky="w")
        self.entry_end = tk.Entry(self.config_frame, width=12, font=('Arial', 10))
        self.entry_end.grid(row=0, column=5, padx=5, sticky="w")
        self.entry_end.insert(0, "20/05/2026")

        # Khung nhỏ chứa nút Excel
        excel_frame = tk.Frame(self.config_frame)
        excel_frame.grid(row=0, column=6, padx=30, sticky="e")
        tk.Button(excel_frame, text="📥 Nhập Excel", command=self.import_excel, bg="#FF9800", fg="white", width=12).pack(side="left", padx=5)
        tk.Button(excel_frame, text="📤 Xuất Excel", command=self.export_excel, bg="#009688", fg="white", width=12).pack(side="left", padx=5)


        # --- FRAME 2: Các nút chức năng chính (Khởi tạo, Tạo lịch) ---
        self.action_frame = tk.Frame(self.root, padx=15, pady=5)
        self.action_frame.pack(fill="x")

        tk.Button(self.action_frame, text="📝 1. Khởi tạo Bảng Tuần Trước", command=self.create_prev_week_grid, 
                  bg="#FF9800", fg="white", font=('Arial', 10, 'bold'), height=1).grid(row=0, column=0, columnspan=3, sticky="we", padx=2)

        tk.Button(self.action_frame, text="🔥 2. Tạo Lịch Mới", command=self.generate_schedule, 
                  bg="#4CAF50", fg="white", font=('Arial', 10, 'bold'), height=1).grid(row=0, column=3, columnspan=3, sticky="we", padx=2)


        # --- FRAME 3: Khung chứa bảng nhập lịch sử tuần trước (Tách riêng biệt) ---
        # Dùng self.root làm cha thay vì input_frame
        self.history_container = tk.Frame(self.root, padx=15, pady=10)
        self.history_container.pack(fill="x")

        # Đây là khung thực tế mà hàm create_prev_week_grid sẽ vẽ các ô vào
        self.prev_grid_frame = tk.Frame(self.history_container)
        self.prev_grid_frame.pack(fill="x") 

        self.prev_shift_entries = {}

        # --- 2. Khung Thống kê ---
        # Thêm một đường kẻ ngang để phân tách
        separator = tk.Frame(self.root, height=2, bd=1, relief="sunken")
        separator.pack(fill="x", padx=10, pady=5)

        self.stats_frame = tk.Frame(self.root, padx=10, pady=10)
        self.stats_frame.pack(fill="x")

        # --- 3. Khung Bảng Lịch ---
        self.main_container = tk.Frame(self.root)
        self.main_container.pack(fill="both", expand=True, padx=10)
        self.canvas = tk.Canvas(self.main_container)
        self.scroll_x = ttk.Scrollbar(self.main_container, orient="horizontal", command=self.canvas.xview)
        self.scroll_y = ttk.Scrollbar(self.main_container, orient="vertical", command=self.canvas.yview)
        self.grid_frame = tk.Frame(self.canvas)
        self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        self.canvas.configure(xscrollcommand=self.scroll_x.set, yscrollcommand=self.scroll_y.set)
        self.scroll_x.pack(side="bottom", fill="x")
        self.scroll_y.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

    def export_excel(self):
        """Xuất file Excel có bố trí 2 hàng header (Thứ/Ngày) giống giao diện"""
        try:
            if not self.name_entries:
                messagebox.showwarning("Thông báo", "Vui lòng tạo lịch trước khi xuất!")
                return

            # --- 1. Thu thập dữ liệu Header ---
            # Dùng dict để lưu: cột index -> [Thứ, Ngày]
            header_info = {}
            for widget in self.grid_frame.winfo_children():
                info = widget.grid_info()
                r, c = info.get("row"), info.get("column")
                if c >= 2:
                    if r == 0: # Hàng Thứ
                        if c not in header_info: header_info[c] = ["", ""]
                        header_info[c][0] = widget.cget("text")
                    elif r == 1: # Hàng Ngày
                        if c not in header_info: header_info[c] = ["", ""]
                        header_info[c][1] = widget.cget("text")

            sorted_cols = sorted(header_info.keys())
            
            # --- 2. Xây dựng danh sách hàng dữ liệu ---
            all_data_rows = []

            # Hàng A: Chứa các "Thứ" (Dùng làm hàng dữ liệu đầu tiên để giả lập header 2 tầng)
            row_thu = ["Thứ", ""] # Cột Nhân viên và Ca trước để trống ở hàng này
            for c in sorted_cols:
                row_thu.append(header_info[c][0])
            all_data_rows.append(row_thu)

            # Hàng tiêu đề chính cho DataFrame (Sẽ là hàng "Ngày")
            main_headers = ["Nhân viên", "Ca trước"]
            for c in sorted_cols:
                main_headers.append(header_info[c][1])

            # Hàng dữ liệu nhân viên
            for i, entry in enumerate(self.name_entries):
                row_idx = i + 2
                staff_name = entry.get()
                
                # Lấy giá trị "Ca trước" (nằm ở cột 1 của hàng đó)
                prev_shift = ""
                for widget in self.grid_frame.winfo_children():
                    w_info = widget.grid_info()
                    if w_info.get("row") == row_idx and w_info.get("column") == 1:
                        prev_shift = widget.cget("text")
                        break
                
                row_content = [staff_name, prev_shift]

                # Lấy các ca làm việc theo ngày
                for c_idx in sorted_cols:
                    val = ""
                    for widget in self.grid_frame.winfo_children():
                        w_info = widget.grid_info()
                        if w_info.get("row") == row_idx and w_info.get("column") == c_idx:
                            val = widget.cget("text")
                            break
                    row_content.append(val)
                
                all_data_rows.append(row_content)

            # --- 3. Xuất file ---
            df = pd.DataFrame(all_data_rows, columns=main_headers)
            
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                title="Lưu lịch giống giao diện"
            )
            
            if file_path:
                # Xuất ra excel, bỏ index
                df.to_excel(file_path, index=False)
                messagebox.showinfo("Thành công", "Đã xuất file Excel giống bố trí ứng dụng!")
                
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể xuất file: {str(e)}")

    def import_excel(self):
        """Đọc file Excel và tự động cập nhật cả Bảng Lịch lẫn Bảng Thống Kê"""
        try:
            file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
            if not file_path: return

            df = pd.read_excel(file_path)
            df.columns = [str(col) for col in df.columns]

            # 1. Kiểm tra cấu trúc file
            is_layout_with_thu = str(df.iloc[0, 0]) == "Thứ"
            actual_staff_count = len(df) - 1 if is_layout_with_thu else len(df)
            
            # Cập nhật ô nhập số lượng nhân viên
            self.entry_staff.delete(0, tk.END)
            self.entry_staff.insert(0, str(actual_staff_count))

            # Xóa các bảng cũ
            for widget in self.grid_frame.winfo_children(): widget.destroy()
            for widget in self.stats_frame.winfo_children(): widget.destroy()
            self.name_entries = []

            # 2. Khởi tạo bộ đếm thống kê
            # stats_counter sẽ lưu: { index_nhan_vien: {"1": số_ca, "2": số_ca, "3": số_ca} }
            stats_counter = {i: {"1": 0, "2": 0, "3": 0} for i in range(actual_staff_count)}

            date_cols = df.columns[2:] 

            # 3. Vẽ Header cho Bảng Lịch
            tk.Label(self.grid_frame, text="Tên nhân viên", width=22, relief="ridge", bg="#D9D9D9", font=('Arial', 10, 'bold')).grid(row=0, column=0, rowspan=2, sticky="nsew")
            tk.Label(self.grid_frame, text="Ca trước", width=10, relief="ridge", bg="#FFD966", font=('Arial', 10, 'bold')).grid(row=0, column=1, rowspan=2, sticky="nsew")

            list_thu = df.iloc[0, 2:].tolist() if is_layout_with_thu else ["Day"] * len(date_cols)
            for i, col_name in enumerate(date_cols):
                tk.Label(self.grid_frame, text=str(list_thu[i]), bg="#D9D9D9", width=12, relief="ridge").grid(row=0, column=i+2)
                tk.Label(self.grid_frame, text=col_name, bg="#808080", fg="white", width=12, relief="ridge", font=('Arial', 10, 'bold')).grid(row=1, column=i+2)

            # 4. Đổ dữ liệu Lịch và đồng thời tính toán Thống Kê
            start_data_idx = 1 if is_layout_with_thu else 0
            for r_idx in range(start_data_idx, len(df)):
                row = df.iloc[r_idx]
                staff_idx = r_idx - start_data_idx
                display_row = staff_idx + 2
                
                # Tên nhân viên
                staff_name = str(row.iloc[0])
                ent = tk.Entry(self.grid_frame, width=22, relief="ridge", justify="center")
                ent.insert(0, staff_name)
                ent.grid(row=display_row, column=0)
                self.name_entries.append(ent)
                
                # Ca trước
                val_prev = str(row.iloc[1]) if pd.notna(row.iloc[1]) and str(row.iloc[1]) != "nan" else "-"
                tk.Label(self.grid_frame, text=val_prev, width=10, relief="ridge", bg="#FFF2CC").grid(row=display_row, column=1)

                # Duyệt từng ô ca làm việc để đếm
                for c_idx, col_header in enumerate(date_cols):
                    val = str(row[col_header]).strip() if pd.notna(row[col_header]) else ""
                    
                    # Cập nhật bộ đếm thống kê
                    if val in ["1", "2", "3"]:
                        stats_counter[staff_idx][val] += 1
                    
                    # Vẽ ô lịch
                    bg = "#C65911" if val == "off" else ("#BDD7EE" if val in ["1","2","3"] else "#E2EFDA")
                    tk.Label(self.grid_frame, text=val, bg=bg, width=12, height=2, relief="ridge").grid(row=display_row, column=c_idx+2)

            # 5. Vẽ Bảng Thống Kê dựa trên stats_counter vừa đếm được
            stat_headers = ["Nhân viên", "Tổng Ca 1", "Tổng Ca 2", "Tổng Ca 3", "Tổng công"]
            for col, text in enumerate(stat_headers):
                tk.Label(self.stats_frame, text=text, font=('Arial', 10, 'bold'), bg="#D9D9D9", width=18, relief="ridge").grid(row=0, column=col)

            for s in range(actual_staff_count):
                name = self.name_entries[s].get()
                c1 = stats_counter[s]["1"]
                c2 = stats_counter[s]["2"]
                c3 = stats_counter[s]["3"]
                total = c1 + c2 + c3
                
                tk.Label(self.stats_frame, text=name, width=18, relief="ridge").grid(row=s+1, column=0)
                tk.Label(self.stats_frame, text=c1, width=18, relief="ridge").grid(row=s+1, column=1)
                tk.Label(self.stats_frame, text=c2, width=18, relief="ridge").grid(row=s+1, column=2)
                tk.Label(self.stats_frame, text=c3, width=18, relief="ridge").grid(row=s+1, column=3)
                tk.Label(self.stats_frame, text=total, width=18, relief="ridge", fg="blue", font=('Arial', 10)).grid(row=s+1, column=4)

            # Cập nhật giao diện
            self.grid_frame.update_idletasks()
            self.canvas.config(scrollregion=self.canvas.bbox("all"))
            messagebox.showinfo("Thành công", "Đã nhập file và cập nhật bảng thống kê!")
                
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể xử lý dữ liệu file: {str(e)}")

    def create_prev_week_grid(self):
        # Xóa bảng cũ nếu đã tạo trước đó
        for widget in self.prev_grid_frame.winfo_children():
            widget.destroy()
        
        self.prev_shift_entries = {}
        self.leave_entries = {}     # Lưu widget Bảng Nghỉ phép
        self.assigned_entries = {}  # Lưu widget Bảng Ca chỉ định

        try:
            num_staff = int(self.entry_staff.get())
            start_date = datetime.strptime(self.entry_start.get(), "%d/%m/%Y")
        except ValueError:
            messagebox.showerror("Lỗi", "Vui lòng nhập đúng định dạng số nhân viên và ngày (dd/mm/yyyy)")
            return

        # --- TẠO 3 SUB-FRAME ---
        frame_prev = tk.Frame(self.prev_grid_frame)
        frame_prev.grid(row=0, column=0, padx=5, sticky="n")
        
        frame_leave = tk.Frame(self.prev_grid_frame)
        frame_leave.grid(row=0, column=1, padx=15, sticky="n")
        
        frame_assign = tk.Frame(self.prev_grid_frame)
        frame_assign.grid(row=0, column=2, padx=5, sticky="n")

        # ==========================================
        # BẢNG 1: LỊCH SỬ TUẦN TRƯỚC
        # ==========================================
        tk.Label(frame_prev, text="LỊCH TUẦN TRƯỚC", font=('Arial', 9, 'bold')).grid(row=0, column=0, columnspan=8, pady=2)
        tk.Label(frame_prev, text="Nhân viên", borderwidth=1, relief="solid", width=12, bg="#D9E1F2").grid(row=1, column=0, sticky="nsew")
        
        days_str = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"]
        for i in range(7):
            d = start_date - timedelta(days=7-i)
            header_text = f"{days_str[d.weekday()]}\n{d.strftime('%d/%m')}"
            tk.Label(frame_prev, text=header_text, borderwidth=1, relief="solid", width=6, bg="#D9E1F2").grid(row=1, column=i+1, sticky="nsew")

        shift_options = ["1", "2", "3", "4", "off"]
        for s in range(num_staff):
            lbl_text = f"NV {s}" if s > 0 else "NV Hành chính"
            tk.Label(frame_prev, text=lbl_text, borderwidth=1, relief="solid", bg="#FCE4D6").grid(row=s+2, column=0, sticky="nsew")
            for i in range(7):
                cb = ttk.Combobox(frame_prev, values=shift_options, width=4, state="readonly")
                cb.set("off")
                cb.grid(row=s+2, column=i+1, padx=1, pady=1)
                self.prev_shift_entries[(s, i)] = cb

        # ==========================================
        # BẢNG 2: NGHỈ PHÉP & NGHỈ BỆNH (Nhập ngày)
        # ==========================================
        tk.Label(frame_leave, text="NGHỈ PHÉP/BỆNH", font=('Arial', 9, 'bold')).grid(row=0, column=0, columnspan=3, pady=2)
        headers_leave = ["Nhân viên", "Nghỉ Phép", "Nghỉ Bệnh"]
        for col, text in enumerate(headers_leave):
            tk.Label(frame_leave, text=text, borderwidth=1, relief="solid", width=12, bg="#FFE699").grid(row=1, column=col, sticky="nsew")

        for s in range(num_staff):
            lbl_text = f"NV {s}" if s > 0 else "NV Hành chính"
            tk.Label(frame_leave, text=lbl_text, borderwidth=1, relief="solid", bg="#FCE4D6").grid(row=s+2, column=0, sticky="nsew")
            
            ent_phep = tk.Entry(frame_leave, width=15)
            ent_phep.grid(row=s+2, column=1, padx=1, pady=1)
            self.leave_entries[(s, "phep")] = ent_phep
            
            ent_benh = tk.Entry(frame_leave, width=15)
            ent_benh.grid(row=s+2, column=2, padx=1, pady=1)
            self.leave_entries[(s, "benh")] = ent_benh

        # ==========================================
        # BẢNG 3: CA CHỈ ĐỊNH CỐ ĐỊNH (Nhập ngày)
        # ==========================================
        tk.Label(frame_assign, text="CHỈ ĐỊNH CA", font=('Arial', 9, 'bold')).grid(row=0, column=0, columnspan=6, pady=2)
        headers_assign = ["Nhân viên", "Ca 1", "Ca 2", "Ca 3", "Ca 4", "Off"]
        for col, text in enumerate(headers_assign):
            tk.Label(frame_assign, text=text, borderwidth=1, relief="solid", width=8 if col>0 else 12, bg="#C6E0B4").grid(row=1, column=col, sticky="nsew")

        for s in range(num_staff):
            lbl_text = f"NV {s}" if s > 0 else "NV Hành chính"
            tk.Label(frame_assign, text=lbl_text, borderwidth=1, relief="solid", bg="#FCE4D6").grid(row=s+2, column=0, sticky="nsew")
            
            for col, ca in enumerate(["1", "2", "3", "4", "off"]):
                ent_ca = tk.Entry(frame_assign, width=10)
                ent_ca.grid(row=s+2, column=col+1, padx=1, pady=1)
                self.assigned_entries[(s, ca)] = ent_ca

    def generate_schedule(self):
        # 1. Lưu lại tên hiện tại
        old_names = [e.get() for e in self.name_entries] if hasattr(self, 'name_entries') else []
                
        # 2. Kiểm tra khởi tạo
        if not hasattr(self, 'prev_shift_entries') or not self.prev_shift_entries:
            messagebox.showwarning("Cảnh báo", "Vui lòng bấm 'Khởi tạo Bảng Tuần Trước' trước khi Tạo lịch mới!")
            return

        # Xóa grid cũ
        for widget in self.grid_frame.winfo_children(): widget.destroy()
        for widget in self.stats_frame.winfo_children(): widget.destroy()
        self.name_entries = [] 

        try:
            num_staff = int(self.entry_staff.get())
            start_date = datetime.strptime(self.entry_start.get(), "%d/%m/%Y")
            end_date = datetime.strptime(self.entry_end.get(), "%d/%m/%Y")
            days_count = (end_date - start_date).days + 1
            current_year = start_date.year

            self.manual_events = {} # Lưu: {(nhân viên_idx, date_obj): "giá_trị_ca"}

            # --- HÀM PHỤ: Xử lý chuỗi ngày ---
            def parse_date_string(date_str):
                dates = []
                if not date_str.strip(): return dates
                parts = [p.strip() for p in date_str.split(",")]
                for p in parts:
                    try:
                        # Trường hợp 1: Chỉ nhập ngày (VD: "27")
                        if p.isdigit():
                            dt = date(current_year, start_date.month, int(p))
                            dates.append(dt)
                        # Trường hợp 2: Nhập ngày/tháng (VD: "27/04")
                        elif len(p.split("/")) == 2:
                            p_full = f"{p}/{current_year}"
                            dt = datetime.strptime(p_full, "%d/%m/%Y").date()
                            dates.append(dt)
                        # Trường hợp 3: Nhập đầy đủ (VD: "27/04/2026")
                        else:
                            dt = datetime.strptime(p, "%d/%m/%Y").date()
                            dates.append(dt)
                    except Exception:
                        pass # Bỏ qua nếu ngày không hợp lệ (VD: 31/02)
                return dates

            # --- 3. ĐỌC DỮ LIỆU TỪ CÁC BẢNG CỐ ĐỊNH ---
            # Bảng nghỉ phép/bệnh
            for s in range(num_staff):
                for l_type in ["phep", "benh"]:
                    ent = self.leave_entries.get((s, l_type))
                    if ent:
                        for d_obj in parse_date_string(ent.get()):
                            self.manual_events[(s, d_obj)] = "off"

            # Bảng ca chỉ định
            for s in range(num_staff):
                for ca_type in ["1", "2", "3", "4", "off"]:
                    ent = self.assigned_entries.get((s, ca_type))
                    if ent:
                        val = "8:00-17:00" if ca_type == "4" else ca_type
                        for d_obj in parse_date_string(ent.get()):
                            self.manual_events[(s, d_obj)] = val

            # --- 4. ĐỌC LỊCH SỬ TUẦN TRƯỚC ---
            staff_history = {}
            original_prev_shifts = {}
            for s in range(num_staff):
                day_list = []
                for i in range(7):
                    val = self.prev_shift_entries.get((s, i))
                    val_str = val.get() if val else "off"
                    if val_str == "4": val_str = "8:00-17:00"
                    day_list.append(val_str)
                
                original_prev_shifts[s] = "/".join(day_list)
                last_day_val = day_list[-1]
                staff_history[s] = last_day_val if last_day_val in ["1", "2", "3", "8:00-17:00"] else "off"

            stats_counter = {s: {"1": 0, "2": 0, "3": 0} for s in range(num_staff)}

            # --- 5. VẼ HEADER ---
            tk.Label(self.grid_frame, text="Tên nhân viên (Sửa tại đây)", width=22, relief="ridge", bg="#D9D9D9", font=('Arial', 10, 'bold')).grid(row=0, column=0, rowspan=2, sticky="nsew")
            tk.Label(self.grid_frame, text="Ca tuần trước", width=12, relief="ridge", bg="#FFD966", font=('Arial', 10, 'bold')).grid(row=0, column=1, rowspan=2, sticky="nsew")

            weekdays = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "CN"]
            for d in range(days_count):
                curr = start_date + timedelta(days=d)
                bg_h = "#808080" if curr.weekday() < 5 else "#A9D08E"
                tk.Label(self.grid_frame, text=weekdays[curr.weekday()], bg="#D9D9D9", width=12, relief="ridge").grid(row=0, column=d+2)
                tk.Label(self.grid_frame, text=curr.strftime("%d/%m"), bg=bg_h, fg="white" if curr.weekday()<5 else "black", width=12, relief="ridge", font=('Arial', 10, 'bold')).grid(row=1, column=d+2)

            for s in range(num_staff):
                name = old_names[s] if s < len(old_names) else ("NV Hành chính" if s == 0 else f"Nhân viên {s}")
                ent = tk.Entry(self.grid_frame, width=22, relief="ridge", justify="center")
                ent.insert(0, name); ent.grid(row=s+2, column=0, sticky="nsew")
                self.name_entries.append(ent)
                tk.Label(self.grid_frame, text=original_prev_shifts[s], width=12, relief="ridge", bg="#FFF2CC", font=('Arial', 8)).grid(row=s+2, column=1, sticky="nsew")

            # --- 6. THUẬT TOÁN PHÂN CA ---
            shift_staff_indices = list(range(1, num_staff))
            weeks = set()
            for d in range(days_count):
                curr = start_date + timedelta(days=d)
                weeks.add((curr.isocalendar()[0], curr.isocalendar()[1]))
            
            # Lịch nghỉ Random (Chỉ áp dụng nếu ngày đó không có manual_events)
            off_days_map = {}
            for y, w in weeks:
                off_counts = {i: 0 for i in range(7)}
                for s in shift_staff_indices:
                    valid_days = [wd for wd in range(7) if (wd < 5 and (len(shift_staff_indices) - off_counts[wd] - 1 >= 2)) or (wd >= 5 and (len(shift_staff_indices) - off_counts[wd] - 1 >= 3))]
                    chosen_off = random.choice(valid_days if valid_days else [0, 1, 2, 3, 4])
                    off_counts[chosen_off] += 1
                    off_days_map[(s, y, w)] = chosen_off
            
            # Vòng lặp từng ngày
            for d in range(days_count):
                curr = start_date + timedelta(days=d)
                curr_date_obj = curr.date()
                wday = curr.weekday()
                iso_y, iso_w, _ = curr.isocalendar()
                
                daily_plan = {}
                is_someone_off = False

                # A. ƯU TIÊN 1: Ràng buộc cố định (Manual)
                for s in range(num_staff):
                    if (s, curr_date_obj) in self.manual_events:
                        val = self.manual_events[(s, curr_date_obj)]
                        daily_plan[s] = val
                        if val == "off" and s != 0: is_someone_off = True

                # B. ƯU TIÊN 2: Nghỉ theo lịch Random (Nếu chưa có ca cố định)
                for s in shift_staff_indices:
                    if s not in daily_plan:
                        if off_days_map.get((s, iso_y, iso_w)) == wday:
                            daily_plan[s] = "off"
                            is_someone_off = True

                # C. Xử lý Nhân viên Hành chính (S = 0)
                if 0 not in daily_plan:
                    if wday >= 5: daily_plan[0] = "off"
                    else: daily_plan[0] = "1" if is_someone_off else "8:00-17:00"

                # D. Điền các ca trực còn thiếu (1, 2, 3)
                shifts_needed = ["1", "2", "3"]
                for s_assigned, val_assigned in daily_plan.items():
                    if val_assigned in shifts_needed: shifts_needed.remove(val_assigned)

                available_staff = [s for s in shift_staff_indices if s not in daily_plan]
                # Sắp xếp theo lịch sử để tránh trực ca 3 xong trực ca 1
                def strictness(s_idx):
                    h = staff_history[s_idx]
                    return 3 if h == "3" else (2 if h == "2" else 1)
                available_staff.sort(key=strictness, reverse=True)

                for s in available_staff:
                    prev = staff_history[s]
                    # Ràng buộc: Ca 3 hôm trước thì hôm nay chỉ được trực ca 3 (để nghỉ) hoặc off
                    # Ở đây đơn giản hóa: chọn ca thấp nhất có thể
                    allowed = ["3"] if prev == "3" else (["2", "3"] if prev == "2" else ["1", "2", "3"])
                    possible = [sh for sh in allowed if sh in shifts_needed]
                    
                    if possible:
                        chosen = random.choice(possible)
                        shifts_needed.remove(chosen)
                        daily_plan[s] = chosen
                    else:
                        daily_plan[s] = "8:00-17:00" if wday < 5 else "off"

                # E. Ghi dữ liệu và Tô màu
                for s in range(num_staff):
                    val = daily_plan.get(s, "off")
                    staff_history[s] = val
                    if val in ["1", "2", "3"]: stats_counter[s][val] += 1
                    
                    # Xác định màu sắc
                    if (s, curr_date_obj) in self.manual_events:
                        bg = "#D1BBFF" # MÀU TÍM cho dữ liệu chỉ định
                    else:
                        bg = "#C65911" if val == "off" else ("#BDD7EE" if val in ["1", "2", "3"] else "#E2EFDA")
                    
                    tk.Label(self.grid_frame, text=val, bg=bg, width=12, height=2, relief="ridge").grid(row=s+2, column=d+2, sticky="nsew")

            # --- 7. BẢNG THỐNG KÊ ---
            stat_headers = ["Nhân viên", "Tổng Ca 1", "Tổng Ca 2", "Tổng Ca 3", "Tổng công"]
            for col, text in enumerate(stat_headers):
                tk.Label(self.stats_frame, text=text, font=('Arial', 10, 'bold'), bg="#D9D9D9", width=18, relief="ridge").grid(row=0, column=col)

            for s in range(num_staff):
                name = self.name_entries[s].get()
                c1, c2, c3 = stats_counter[s]["1"], stats_counter[s]["2"], stats_counter[s]["3"]
                tk.Label(self.stats_frame, text=name, width=18, relief="ridge").grid(row=s+1, column=0)
                tk.Label(self.stats_frame, text=c1, width=18, relief="ridge").grid(row=s+1, column=1)
                tk.Label(self.stats_frame, text=c2, width=18, relief="ridge").grid(row=s+1, column=2)
                tk.Label(self.stats_frame, text=c3, width=18, relief="ridge").grid(row=s+1, column=3)
                tk.Label(self.stats_frame, text=c1+c2+c3, width=18, relief="ridge", fg="blue", font=('Arial', 10, 'bold')).grid(row=s+1, column=4)

            self.grid_frame.update_idletasks()
            self.canvas.config(scrollregion=self.canvas.bbox("all"))

        except Exception as e:
            messagebox.showerror("Lỗi hệ thống", f"Chi tiết lỗi: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ShiftScheduler(root)
    root.mainloop()
