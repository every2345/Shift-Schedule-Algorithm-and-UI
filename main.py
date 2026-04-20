import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
import random
import pandas as pd

class ShiftScheduler:
    def __init__(self, root):
        self.root = root
        self.root.title("Hệ Thống Phân Ca Tự Động & Excel")
        self.root.geometry("1250x900")
        
        self.name_entries = []
        self.manual_events = {} 

        # --- 1. Khung nhập liệu ---
        input_frame = tk.Frame(self.root, padx=10, pady=10)
        input_frame.pack(fill="x")

        tk.Label(input_frame, text="Số nhân viên:").grid(row=0, column=0, sticky="w")
        self.entry_staff = tk.Entry(input_frame, width=10)
        self.entry_staff.grid(row=0, column=1, padx=5, sticky="w")
        self.entry_staff.insert(0, "4")

        tk.Label(input_frame, text="Bắt đầu:").grid(row=0, column=2, padx=5)
        self.entry_start = tk.Entry(input_frame, width=12)
        self.entry_start.grid(row=0, column=3, padx=5)
        self.entry_start.insert(0, "21/04/2026")

        tk.Label(input_frame, text="Kết thúc:").grid(row=0, column=4, padx=5)
        self.entry_end = tk.Entry(input_frame, width=12)
        self.entry_end.grid(row=0, column=5, padx=5)
        self.entry_end.insert(0, "20/05/2026")

        # Nút điều khiển Excel
        excel_frame = tk.Frame(input_frame)
        excel_frame.grid(row=0, column=6, padx=20)
        
        tk.Button(excel_frame, text="📥 Nhập Excel", command=self.import_excel, bg="#FF9800", fg="white").pack(side="left", padx=2)
        tk.Button(excel_frame, text="📤 Xuất Excel", command=self.export_excel, bg="#009688", fg="white").pack(side="left", padx=2)

        tk.Label(input_frame, text="Ca trước:").grid(row=1, column=0, sticky="w")
        self.entry_prev_shifts = tk.Entry(input_frame, width=40)
        self.entry_prev_shifts.grid(row=1, column=1, columnspan=3, padx=5, pady=5, sticky="w")
        self.entry_prev_shifts.insert(0, "1, 2, 3, off")

        tk.Button(input_frame, text="🔥 Tạo Lịch Mới", command=self.generate_schedule, bg="#4CAF50", fg="white", font=('Arial', 10, 'bold')).grid(row=1, column=4, columnspan=2, padx=5)

        # --- 2. Khung Thống kê ---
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

    def generate_schedule(self):
        # Lưu lại tên hiện tại trước khi xóa grid để không bị mất tên đã nhập
        old_names = [e.get() for e in self.name_entries]
        
        for widget in self.grid_frame.winfo_children(): widget.destroy()
        for widget in self.stats_frame.winfo_children(): widget.destroy()
        self.name_entries = [] # Reset danh sách entry

        try:
            num_staff = int(self.entry_staff.get())
            start_date = datetime.strptime(self.entry_start.get(), "%d/%m/%Y")
            end_date = datetime.strptime(self.entry_end.get(), "%d/%m/%Y")
            days_count = (end_date - start_date).days + 1

            # Xử lý lịch sử ca ngày hôm trước
            prev_input = self.entry_prev_shifts.get().replace(" ", "").split(",")
            staff_history = {}
            original_prev_shifts = {}
            for s in range(num_staff):
                val = prev_input[s] if s < len(prev_input) else "off"
                original_prev_shifts[s] = val
                if val in ["1", "2", "3"]: staff_history[s] = val
                elif "8" in val.lower(): staff_history[s] = "8:00-17:00"
                else: staff_history[s] = "off"

            stats_counter = {s: {"1": 0, "2": 0, "3": 0} for s in range(num_staff)}
# --- 1. Header ---
            tk.Label(self.grid_frame, text="Tên nhân viên (Có thể sửa)", width=22, relief="ridge", bg="#D9D9D9", font=('Arial', 10, 'bold')).grid(row=0, column=0, rowspan=2, sticky="nsew")
            tk.Label(self.grid_frame, text="Ca trước", width=10, relief="ridge", bg="#FFD966", font=('Arial', 10, 'bold')).grid(row=0, column=1, rowspan=2, sticky="nsew")

            weekdays = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
            for d in range(days_count):
                curr = start_date + timedelta(days=d)
                bg_h = "#808080" if curr.weekday() < 5 else "#A9D08E"
                tk.Label(self.grid_frame, text=weekdays[curr.weekday()], bg="#D9D9D9", width=12, relief="ridge").grid(row=0, column=d+2)
                tk.Label(self.grid_frame, text=curr.day, bg=bg_h, fg="white" if curr.weekday()<5 else "black", width=12, relief="ridge", font=('Arial', 10, 'bold')).grid(row=1, column=d+2)

# --- 2. Tạo ô nhập tên và cột Ca ---
            for s in range(num_staff):
                # Xác định tên mặc định hoặc dùng tên cũ nếu có
                if s < len(old_names):
                    default_name = old_names[s]
                else:
                    default_name = "NV1 (Hành chính)" if s == 0 else f"Nhân viên {s+1}"
                
                # Tạo Entry thay vì Label
                ent_name = tk.Entry(self.grid_frame, width=22, relief="ridge", justify="center", font=('Arial', 10))
                ent_name.insert(0, default_name)
                ent_name.grid(row=s+2, column=0, sticky="nsew")
                self.name_entries.append(ent_name) # Lưu lại để dùng cho thống kê

                tk.Label(self.grid_frame, text=original_prev_shifts[s], width=10, relief="ridge", bg="#FFF2CC").grid(row=s+2, column=1, sticky="nsew")

# --- 3. Xếp lịch ---

            # Tạo danh sách chỉ số (index) cho nhân viên trực ca (bắt đầu từ 1 đến hết num_staff)
            # Nhân viên index 0 thường là NV hành chính nên không nằm trong danh sách này.
            shift_staff_indices = list(range(1, num_staff))

            # Khởi tạo một set (tập hợp) để lưu trữ các tuần duy nhất có trong khoảng thời gian xếp lịch
            weeks = set()

            # Duyệt qua từng ngày trong tổng số ngày cần xếp lịch
            for d in range(days_count):

                # Tính toán ngày hiện tại dựa trên ngày bắt đầu và biến chạy d (ngày)
                curr = start_date + timedelta(days=d)

                # Lấy thông tin (Năm, Số tuần) theo chuẩn ISO và thêm vào set weeks
                weeks.add((curr.isocalendar()[0], curr.isocalendar()[1]))
            
            # Khởi tạo từ điển để lưu ngày nghỉ cố định: {(nhân viên, năm, tuần): thứ_trong_tuần}
            off_days_map = {}
            for y, w in weeks:
                off_counts = {i: 0 for i in range(7)}

                # Duyệt qua từng tuần đã thu thập được
                for s in shift_staff_indices:

                    # Xác định các ngày "hợp lệ" để nhân viên s có thể nghỉ trong tuần này:
                    # - Nếu là ngày thường (wd < 5): Tổng số NV trực - số người đã nghỉ - 1 (bản thân) phải >= 2 người đi làm.
                    # - Nếu là cuối tuần (wd >= 5): Tổng số NV trực - số người đã nghỉ - 1 phải >= 3 người đi làm.
                    valid_days = [wd for wd in range(7) if (wd < 5 and (len(shift_staff_indices) - off_counts[wd] - 1 >= 2)) or (wd >= 5 and (len(shift_staff_indices) - off_counts[wd] - 1 >= 3))]

                    # Chọn ngẫu nhiên 1 ngày nghỉ từ danh sách ngày hợp lệ (nếu không có, mặc định chọn Thứ 2 - Thứ 6)
                    chosen_off = random.choice(valid_days if valid_days else [0, 1, 1, 1, 2, 2, 2, 3, 4])

                    # Cập nhật bộ đếm: thứ này đã có thêm 1 người nghỉ
                    off_counts[chosen_off] += 1

                    # Lưu vào bản đồ: Nhân viên s, vào tuần w năm y sẽ nghỉ vào thứ chosen_off
                    off_days_map[(s, y, w)] = chosen_off
            
            # Duyệt qua từng ngày trong khoảng thời gian cần xếp lịch
            for d in range(days_count):

                # Tính toán ngày hiện tại
                curr = start_date + timedelta(days=d)

                # Lấy thứ trong tuần (0=Thứ 2, 6=Chủ Nhật)
                wday = curr.weekday()

                # Lấy thông tin năm và số tuần ISO hiện tại
                iso_y, iso_w, _ = curr.isocalendar()

                # Khởi tạo kế hoạch trong ngày: {nhân viên: ca_làm_việc}
                daily_plan = {}

                # Danh sách nhân viên không nghỉ, sẵn sàng để nhận ca trực (1, 2, 3)
                available_shift_staff = []

                # Biến cờ đánh dấu xem trong ngày hôm nay có nhân viên trực ca nào nghỉ hay không
                is_someone_off = False

                # Kiểm tra trạng thái nghỉ cho từng nhân viên trực ca
                for s in shift_staff_indices:

                    # Truy vấn bản đồ ngày nghỉ: Nếu thứ hôm nay trùng với ngày nghỉ đã định của nhân viên s
                    if off_days_map.get((s, iso_y, iso_w)) == wday:

                        # Gán trạng thái là "off" (nghỉ)
                        daily_plan[s] = "off"

                        # Đánh dấu có người nghỉ để sau này NV hành chính (NV0) biết để đi làm thay
                        is_someone_off = True
                    else:

                        # Nếu không nghỉ, thêm vào danh sách chờ phân ca
                        available_shift_staff.append(s)

                # Nếu là cuối tuần (Thứ 7 = 5, Chủ Nhật = 6), nhân viên hành chính nghỉ
                if wday >= 5: 
                    daily_plan[0] = "off"

                # Nếu là ngày thường:
                else: 

                    # Nếu có NV trực ca nghỉ (is_someone_off đã xác định ở đoạn trước), NV 0 làm Ca 1
                    # Nếu không có ai nghỉ, NV 0 làm giờ hành chính cố định "8:00-17:00"
                    daily_plan[0] = "1" if is_someone_off else "8:00-17:00"

                # Khởi tạo danh sách 3 ca trực thiết yếu trong ngày
                shifts_to_fill = ["1", "2", "3"]

                # Nếu NV 0 đã nhận trực Ca 1, xóa Ca 1 khỏi danh sách cần người (vì đã có người làm)
                if daily_plan[0] == "1": shifts_to_fill.remove("1")

                def strictness(s_idx):
                    h = staff_history[s_idx]
                    return 3 if h == "3" else (2 if h == "2" else 1)
                available_shift_staff.sort(key=strictness, reverse=True)

                for s in available_shift_staff:
                    prev = staff_history[s]
                    allowed = ["3"] if prev == "3" else (["2", "3"] if prev == "2" else ["1", "2", "3"])
                    possible = [sh for sh in allowed if sh in shifts_to_fill]
                    if possible:
                        if len(possible) > 1 and "3" in possible:
                            chosen = random.choice([sh for sh in possible if sh != "3"])
                        else:
                            chosen = random.choice(possible)
                        if chosen in shifts_to_fill: shifts_to_fill.remove(chosen)
                    else:
                        safe_allowed = [sh for sh in allowed if sh != "3"]
                        chosen = random.choice(safe_allowed) if safe_allowed else "3"
                    daily_plan[s] = chosen

                for s in range(num_staff):
                    val = daily_plan.get(s, "off")
                    staff_history[s] = val
                    if val in ["1", "2", "3"]: stats_counter[s][val] += 1
                    bg = "#C65911" if val == "off" else ("#BDD7EE" if val in ["1", "2", "3"] else "#E2EFDA")
                    tk.Label(self.grid_frame, text=val, bg=bg, width=12, height=2, relief="ridge").grid(row=s+2, column=d+2, sticky="nsew")

            # --- 4. Thống Kê ---
            headers = ["Nhân viên", "Tổng Ca 1", "Tổng Ca 2", "Tổng Ca 3", "Tổng công"]
            for col, text in enumerate(headers):
                tk.Label(self.stats_frame, text=text, font=('Arial', 10, 'bold'), bg="#D9D9D9", width=18, relief="ridge").grid(row=0, column=col)

            for s in range(num_staff):
                # Lấy tên từ Entry đã nhập
                current_name = self.name_entries[s].get()
                c1, c2, c3 = stats_counter[s]["1"], stats_counter[s]["2"], stats_counter[s]["3"]
                tk.Label(self.stats_frame, text=current_name, width=18, relief="ridge").grid(row=s+1, column=0)
                tk.Label(self.stats_frame, text=c1, width=18, relief="ridge").grid(row=s+1, column=1)
                tk.Label(self.stats_frame, text=c2, width=18, relief="ridge").grid(row=s+1, column=2)
                tk.Label(self.stats_frame, text=c3, width=18, relief="ridge").grid(row=s+1, column=3)
                tk.Label(self.stats_frame, text=c1+c2+c3, width=18, relief="ridge", fg="blue").grid(row=s+1, column=4)

            self.grid_frame.update_idletasks()
            self.canvas.config(scrollregion=self.canvas.bbox("all"))

        except Exception as e:
            messagebox.showerror("Lỗi", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = ShiftScheduler(root)
    root.mainloop()
