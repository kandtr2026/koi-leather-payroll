import pandas as pd
import numpy as np
from datetime import datetime, time

class SalaryCalculator:
    """
    Logic xử lý lương cho dự án #koi.
    Sử dụng Tên nhân viên (Name) làm khóa chính để so khớp.
    """
    def __init__(self, checkin_df, staff_df, standard_days=25, paid_holidays=None):
        self.df_checkin = checkin_df
        self.df_staff = staff_df
        self.standard_days = standard_days
        # Ngày nghỉ có lương (vd ngày văn hoá công ty): list date / chuỗi 'YYYY-MM-DD'.
        self.paid_holidays = sorted({pd.Timestamp(d).normalize() for d in (paid_holidays or [])})
        
        # Merge dữ liệu chấm công với danh sách nhân viên
        self.df = pd.merge(self.df_checkin, self.df_staff, on='Name', how='left')
        self.df_final = None

    @staticmethod
    def smart_parse_dates(series):
        """
        Parse cột Date thông minh:
        - Nếu đã là datetime → giữ nguyên
        - Nếu format YYYY-MM-DD (ISO) → KHÔNG dùng dayfirst (tránh đảo ngày/tháng)
        - Nếu format DD-MM-YYYY hoặc DD/MM/YYYY → dùng dayfirst=True
        """
        if pd.api.types.is_datetime64_any_dtype(series):
            return series
        
        # Lấy sample để detect format
        sample_values = series.dropna().astype(str).head(10)
        if sample_values.empty:
            return pd.to_datetime(series, errors='coerce')
        
        sample = sample_values.iloc[0].strip()
        
        # Detect: nếu bắt đầu bằng 4 chữ số → YYYY-... → ISO format
        if len(sample) >= 4 and sample[:4].isdigit() and int(sample[:4]) > 1900:
            return pd.to_datetime(series, dayfirst=False, errors='coerce')
        else:
            # DD-MM-YYYY hoặc DD/MM/YYYY → dayfirst
            return pd.to_datetime(series, dayfirst=True, errors='coerce')

    @staticmethod
    def parse_pasted_text(text):
        """
        Xử lý dữ liệu văn bản được dán từ Hanet/Excel (thường là Tab-separated).
        """
        import io
        if not text or len(text.strip()) == 0:
            return pd.DataFrame()
        
        try:
            df = pd.read_csv(io.StringIO(text), sep='\t', header=None)
            if df.shape[1] == 1:
                df = pd.read_csv(io.StringIO(text), sep=',', header=None)
        except:
            return pd.DataFrame()
            
        return df

    @staticmethod
    def parse_hanet_wide(file_path):
        """Đọc từ file Excel."""
        if file_path is None: return pd.DataFrame()
        try:
            df_raw = pd.read_excel(file_path, header=None)
            return SalaryCalculator.process_dataframe(df_raw)
        except Exception as e:
            raise ValueError(f"Lỗi đọc file Excel: {e}")

    @staticmethod
    def process_dataframe(df_raw):
        """Hàm xử lý bảng dữ liệu (Pasted hoặc Excel)."""
        if df_raw is None or len(df_raw) == 0:
            return pd.DataFrame()

        # 1. Tìm dòng tiêu đề
        header_row_idx = -1
        header_col_idx = 0
        for i in range(min(50, len(df_raw))):
            for j in range(min(15, len(df_raw.columns))):
                val = str(df_raw.iloc[i, j]).strip().upper()
                if val in ["ID", "MÃ NV", "EMPLOYEE ID", "MÃ NHÂN VIÊN", "MÃ_NV", "STT", "TÊN"]:
                    header_row_idx = int(i)
                    header_col_idx = int(j)
                    break
            if header_row_idx != -1: break
        
        if header_row_idx == -1:
             header_row_idx = 0
             header_col_idx = 0

        # 2. Định vị cột ngày tháng và tạo bản đồ mapping
        start_time_col = -1
        for j in range(len(df_raw.columns)):
            val = str(df_raw.iloc[header_row_idx, j])
            if any(char.isdigit() for char in val) and ('-' in val or '/' in val):
                start_time_col = int(j)
                break
            # Cũng check nếu cột header là datetime object
            raw_val = df_raw.iloc[header_row_idx, j]
            if isinstance(raw_val, datetime):
                start_time_col = int(j)
                break
        
        if start_time_col == -1:
             start_time_col = int(header_col_idx) + 5 
             
        if start_time_col >= len(df_raw.columns):
             start_time_col = 5

        col_to_date = {}
        last_date = None
        
        # Thử lấy dòng chứa ngày
        row_temp = df_raw.iloc[header_row_idx].values
        if header_row_idx > 0:
            check_val = str(row_temp[min(int(start_time_col), len(row_temp)-1)])
            if not any(char.isdigit() for char in check_val):
                row_temp = df_raw.iloc[header_row_idx - 1].values

        for j in range(int(start_time_col), len(df_raw.columns)):
            val_d = row_temp[j]
            if pd.notna(val_d) and str(val_d).strip() not in ['', '-', 'nan', 'NaN']:
                if isinstance(val_d, datetime):
                    last_date = val_d.strftime("%Y-%m-%d")
                else:
                    last_date = str(val_d).strip().replace('/', '-')
            col_to_date[int(j)] = last_date

        # 3. Duyệt dữ liệu nhân viên
        long_data = []
        name_col = -1
        for j in range(int(header_col_idx), min(int(header_col_idx) + 5, len(df_raw.columns))):
            if "TÊN" in str(df_raw.iloc[header_row_idx, j]).upper():
                name_col = int(j)
                break
        if name_col == -1: name_col = int(header_col_idx) + 1

        for r in range(header_row_idx + 1, len(df_raw)):
            row_data = df_raw.iloc[r]
            if len(row_data) <= name_col: continue
            emp_name = str(row_data.iloc[name_col]).strip()
            if not emp_name or emp_name.lower() in ['nan', 'none', '']: continue

            # Duyệt các cặp cột (Vào - Ra)
            for c in range(int(start_time_col), len(df_raw.columns) - 1, 2):
                current_date_str = col_to_date.get(int(c))

                check_in = row_data.iloc[int(c)]
                check_out = row_data.iloc[int(c) + 1]
                
                def is_valid(v):
                    if pd.isna(v): return False
                    s = str(v).strip().lower()
                    return s not in ['', '-', 'nan', 'none', '0:00', '00:00']

                if is_valid(check_in) or is_valid(check_out):
                    if not current_date_str: continue 
                    long_data.append({
                        'Name': emp_name,
                        'Date': current_date_str,
                        'Check-in': check_in,
                        'Check-out': check_out
                    })
        
        if not long_data:
            raise ValueError("⚠️ Dữ liệu rỗng hoặc không đúng định dạng. Hãy copy toàn bộ bảng bao gồm cả tiêu đề.")

        return pd.DataFrame(long_data)

    def process_timeintervals(self):
        """Bước tính toán chi tiết từng cặp giờ Vào-Ra."""
        # --- CẤU HÌNH THỜI GIAN ---
        START_TIME = time(9, 0)
        END_TIME = time(18, 0)
        LUNCH_START = time(12, 0)
        LUNCH_END = time(13, 0)
        OT_START = time(18, 30)

        def safe_time_parse(t):
            if pd.isna(t) or str(t).strip() in ['', '-', 'nan', 'NaN']: return None
            if isinstance(t, time): return t
            if isinstance(t, datetime): return t.time()
            
            t_str = str(t).strip()
            formats = ["%H:%M", "%H:%M:%S", "%I:%M %p", "%I:%M:%S %p", "%H:%M "]
            for fmt in formats:
                try:
                    return datetime.strptime(t_str, fmt).time()
                except:
                    continue
            
            try:
                if ':' in t_str:
                    parts = t_str.split(':')
                    h = int(parts[0])
                    m = int(parts[1])
                    return time(h, m)
            except:
                pass
                
            return None

        # Pre-processing
        # FIX: Dùng smart_parse_dates thay vì dayfirst=True cứng
        # process_dataframe tạo Date dạng YYYY-MM-DD → KHÔNG được dùng dayfirst=True
        self.df['Date'] = SalaryCalculator.smart_parse_dates(self.df['Date'])
        self.df['IsSunday'] = self.df['Date'].dt.weekday == 6
        self.df['InTime'] = self.df['Check-in'].apply(safe_time_parse)
        self.df['OutTime'] = self.df['Check-out'].apply(safe_time_parse)

        # Kiểm tra khớp nhân viên
        if self.df['Role'].isna().all():
            raise ValueError("⚠️ Không có nhân viên nào trong file khớp với danh sách quản lý!\nHành động: Hãy kiểm tra lại cột Tên (Name) ở cả 2 bên.")

        results = []
        for _, row in self.df.iterrows():
            role = row['Role']
            in_t = row['InTime']
            out_t = row['OutTime']
            base = row['Base Salary']
            s_type = row['Salary Type']
            
            res = {
                'Late_Min': 0, 'Early_Min': 0, 'OT_Hours': 0, 'Work_Hours': 0, 
                'Work_Day': 0, 'Penalty_Amt': 0, 'OT_Amt': 0, 'Daily_Pay': 0,
                'Sunday_Bonus': 0, 'Paid_Min': 0, 'Note': ''
            }

            if in_t is None or out_t is None:
                results.append(res)
                continue

            # LUẬT (A Khoa 06/12/2026): làm bao nhiêu PHÚT trả bấy nhiêu phút theo đơn giá.
            # Lương Tháng/Ngày: chỉ tính phút nằm trong khung START–END, trừ nghỉ trưa
            # (đến sớm trước 9:00 không cộng; sau 18:30 là OT tính riêng). Đủ khung = 480 phút = 1 công.
            # Không còn "đủ công rồi phạt trễ/sớm": Late/Early chỉ để xem, Penalty_Amt = 0.
            t_in = datetime.combine(datetime.min, in_t)
            t_out = datetime.combine(datetime.min, out_t)
            duration = (t_out - t_in).total_seconds() / 3600
            if role != 'Saleman':
                if in_t < LUNCH_START and out_t > LUNCH_END:
                    duration -= 1
            res['Work_Hours'] = max(0, duration)

            actual_start = time(14, 0) if "Tường Photo" in str(row['Name']) else START_TIME
            if in_t > actual_start:
                res['Late_Min'] = (datetime.combine(datetime.min, in_t) - datetime.combine(datetime.min, actual_start)).total_seconds() / 60
            if out_t < END_TIME:
                res['Early_Min'] = (datetime.combine(datetime.min, END_TIME) - datetime.combine(datetime.min, out_t)).total_seconds() / 60

            def paid_minutes():
                s_ = max(t_in, datetime.combine(datetime.min, actual_start))
                e_ = min(t_out, datetime.combine(datetime.min, END_TIME))
                if e_ <= s_: return 0.0
                m = (e_ - s_).total_seconds() / 60
                ls = max(s_, datetime.combine(datetime.min, LUNCH_START))
                le = min(e_, datetime.combine(datetime.min, LUNCH_END))
                if le > ls: m -= (le - ls).total_seconds() / 60
                return max(0.0, m)

            # 3. OT (giữ nguyên)
            if role in ['Thợ thủ công', 'Thợ thủ công tập sự'] and not row['IsSunday']:
                if out_t > OT_START:
                    res['OT_Hours'] = (datetime.combine(datetime.min, out_t) - datetime.combine(datetime.min, OT_START)).total_seconds() / 3600

            # 4. Quy đổi tiền
            hourly_rate = 0
            if s_type == 'Tháng': hourly_rate = base / self.standard_days / 8
            elif s_type == 'Ngày': hourly_rate = base / 8
            elif s_type == 'Giờ': hourly_rate = base

            res['OT_Amt'] = res['OT_Hours'] * hourly_rate * 1.2
            res['Penalty_Amt'] = 0

            if s_type == 'Cứng':
                res['Work_Day'] = 1
                res['Daily_Pay'] = 0
            elif s_type == 'Giờ':
                res['Work_Day'] = 1
                res['Paid_Min'] = round(res['Work_Hours'] * 60)
                res['Daily_Pay'] = res['Paid_Min'] * base / 60
            else:
                mins = round(paid_minutes())
                res['Paid_Min'] = mins
                # Ngày công = có đi làm trong khung giờ (đếm nguyên ngày); tiền tính theo phút thật.
                res['Work_Day'] = 1 if mins > 0 else 0
                res['Daily_Pay'] = mins * hourly_rate / 60

            if row['IsSunday'] and role in ['Thợ thủ công', 'Thợ thủ công tập sự']:
                res['Sunday_Bonus'] = res['Daily_Pay']
            else:
                res['Sunday_Bonus'] = 0

            results.append(res)

        self.df_final = pd.concat([self.df.reset_index(drop=True), pd.DataFrame(results)], axis=1)

        # Ngày nghỉ có lương: NV lương Tháng/Ngày (đang có trong file chấm công) không chấm ngày đó
        # → cộng 1 công đủ (480 phút). Ai vẫn đi làm ngày đó thì giữ dòng thật, không cộng thêm.
        if self.paid_holidays:
            extra = []
            staff_rows = self.df_final.dropna(subset=['Role']).drop_duplicates('Name')
            for _, st_ in staff_rows.iterrows():
                if st_['Salary Type'] not in ('Tháng', 'Ngày'): continue
                worked = set(pd.to_datetime(self.df_final.loc[self.df_final['Name'] == st_['Name'], 'Date']).dt.normalize())
                daily = st_['Base Salary'] / self.standard_days if st_['Salary Type'] == 'Tháng' else st_['Base Salary']
                for h in self.paid_holidays:
                    if h in worked: continue
                    r_ = {c: st_[c] for c in ('Name', 'Role', 'Base Salary', 'Salary Type', 'Revenue', 'Group Order') if c in st_}
                    r_.update({'Date': h, 'Check-in': '', 'Check-out': '', 'IsSunday': h.weekday() == 6,
                               'Late_Min': 0, 'Early_Min': 0, 'OT_Hours': 0, 'Work_Hours': 8, 'Work_Day': 1,
                               'Penalty_Amt': 0, 'OT_Amt': 0, 'Daily_Pay': daily, 'Sunday_Bonus': 0,
                               'Paid_Min': 480, 'Note': 'Nghỉ có lương'})
                    extra.append(r_)
            if extra:
                self.df_final = pd.concat([self.df_final, pd.DataFrame(extra)], ignore_index=True)
                self.df_final = self.df_final.sort_values(['Name', 'Date']).reset_index(drop=True)
        return self.df_final

    def calculate_monthly_salary(self):
        """Tổng hợp lương tháng."""
        if self.df_final is None: return None
        
        df_safe = self.df_final.fillna({'Role': 'Unknown', 'Base Salary': 0, 'Salary Type': 'Unknown', 'Revenue': 0})
        
        grouped = df_safe.groupby(['Name', 'Role', 'Base Salary', 'Salary Type', 'Revenue'])
        summary = []

        all_dates = pd.to_datetime(self.df_final['Date'].dropna().unique())
        all_saturdays = all_dates[all_dates.weekday == 5]

        for info, group in grouped:
            name, role, base, s_type, revenue = info
            
            total_penalty = group['Penalty_Amt'].sum()
            total_ot = group['OT_Amt'].sum()
            total_sunday_bonus = group['Sunday_Bonus'].sum()
            
            base_earned = group['Daily_Pay'].sum()
            if s_type == 'Cứng':
                base_earned = base
            work_metric = group['Work_Day'].sum() if role not in ['Saleman', 'Intern'] else group['Work_Hours'].sum()

            # Đặc cách Tường Photo
            if "Tường Photo" in str(name):
                worked_dates = pd.to_datetime(group['Date']).dt.date.unique()
                for sat in all_saturdays:
                    if sat.date() not in worked_dates:
                        day_val = (base / self.standard_days) if s_type == 'Tháng' else base
                        base_earned += day_val
                        if role not in ['Saleman', 'Intern']:
                            work_metric += 1
            
            # Hoa hồng (A Khoa 06/12/2026): Doanh thu × Commission % (cột trong employees.csv).
            # Không có cột % thì giữ luật bậc cũ cho Saleman.
            pct = self._pct(name)
            commission = 0
            if pct is not None:
                commission = revenue * pct / 100
            elif role == 'Saleman' and revenue >= 80_000_000:
                if revenue <= 120_000_000:
                    commission = revenue * 0.03
                else:
                    commission = (120_000_000 * 0.03) + (revenue - 120_000_000) * 0.05
            
            total_income = base_earned + total_ot + total_sunday_bonus + commission - total_penalty
            
            paid_min = group['Paid_Min'].fillna(0).sum() if 'Paid_Min' in group else 0
            sun_mask = group['IsSunday'].fillna(False).astype(bool) if 'IsSunday' in group else False
            sun_min = group.loc[sun_mask, 'Paid_Min'].fillna(0).sum() if 'Paid_Min' in group else 0
            per_min = (base / self.standard_days / 480) if s_type == 'Tháng' else ((base / 480) if s_type == 'Ngày' else (base / 60))
            summary.append({
                'Tên': name,
                'Loại lương': s_type,
                'Ngày công chuẩn': self.standard_days,
                'Đơn giá/phút': per_min,
                'Phút làm': paid_min,
                'Phút làm CN': sun_min,
                'Giờ OT': group['OT_Hours'].sum(),
                'Chức vụ': role,
                'Lương Cơ Bản': base,
                'Doanh Thu': revenue,
                'Hoa Hồng': commission,
                'Ngày công/Giờ công': work_metric,
                'Lương Ngày Thường': base_earned,
                'Lương Chủ Nhật': total_sunday_bonus,
                'Tiền OT': total_ot,
                'Phạt (Trễ/Sớm)': total_penalty,
                'Tổng Thực Lãnh': total_income
            })

        done = {r['Tên'] for r in summary}
        for _, st_ in self.df_staff.iterrows():
            n = str(st_['Name']).strip()
            if n in done or st_.get('Salary Type') != 'Cứng': continue
            base = float(st_['Base Salary']); rev = float(st_.get('Revenue') or 0)
            pct = self._pct(n); com = rev * pct / 100 if pct is not None else 0
            summary.append({'Tên': n, 'Loại lương': 'Cứng', 'Ngày công chuẩn': self.standard_days, 'Đơn giá/phút': 0,
                            'Phút làm': 0, 'Phút làm CN': 0, 'Giờ OT': 0, 'Chức vụ': st_['Role'], 'Lương Cơ Bản': base,
                            'Doanh Thu': rev, 'Hoa Hồng': com, 'Ngày công/Giờ công': 0, 'Lương Ngày Thường': base,
                            'Lương Chủ Nhật': 0, 'Tiền OT': 0, 'Phạt (Trễ/Sớm)': 0, 'Tổng Thực Lãnh': base + com})
        return pd.DataFrame(summary)

    def _pct(self, name):
        if 'Commission %' not in self.df_staff.columns: return None
        m = self.df_staff[self.df_staff['Name'].astype(str).str.strip() == str(name).strip()]
        if m.empty or pd.isna(m.iloc[0]['Commission %']): return None
        v = float(m.iloc[0]['Commission %'])
        return v if v > 0 else None
