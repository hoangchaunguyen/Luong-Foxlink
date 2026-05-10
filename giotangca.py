import pandas as pd
import numpy as np
from datetime import date, datetime, time, timedelta

# ==========================================
# 1. CẤU HÌNH HỆ THỐNG (Thay đổi tại đây)
# ==========================================
CURRENT_YEAR = 2026
CURRENT_MONTH = 4

# Danh sách ngày Lễ chính thức (Ngày 26/4 là Giỗ Tổ)
OFFICIAL_HOLIDAYS = {
    # 1. Tết Dương Lịch
    date(2026, 1, 1),
    
    # 2. Tết Nguyên Đán (Bính Ngọ)
    date(2026, 2, 16),  # 29 Tết
    date(2026, 2, 17),  # Mùng 1 Tết
    date(2026, 2, 18),  # Mùng 2 Tết
    date(2026, 2, 19),  # Mùng 3 Tết
    date(2026, 2, 20),  # Mùng 4 Tết
    
    # 3. Giỗ tổ Hùng Vương (10/3 Âm lịch)
    date(2026, 4, 26),
    
    # 4. Giải phóng miền Nam (30/4) & Quốc tế Lao động (1/1)
    date(2026, 4, 30),
    date(2026, 5, 1),
    
    # 5. Quốc khánh (2/9)
    date(2026, 9, 2),
    date(2026, 9, 3),    # Ngày liền kề Quốc khánh theo quy định mới
}

# Danh sách ngày nghỉ bù được tính như Chủ Nhật (Theo yêu cầu của bạn cho ngày 27/4)
COMPENSATORY_SUNDAYS = {
    date(2026, 4, 27), 
}

# ==========================================
# 2. CÁC HÀM TRỢ GIÚP (HELPER FUNCTIONS)
# ==========================================

def parse_time(t):
    """Xử lý mọi định dạng giờ: '800', '1730', '18:00', v.v."""
    if isinstance(t, (time, datetime)):
        return t if isinstance(t, time) else t.time()
    t_str = str(t).replace(' ', '').strip().replace(':', '')
    try:
        if len(t_str) <= 2: return time(int(t_str), 0)
        if len(t_str) == 3: return time(int(t_str[0]), int(t_str[1:]))
        if len(t_str) == 4: return time(int(t_str[:2]), int(t_str[2:]))
    except: pass
    return time(0, 0)

def split_day_night_ratio(start_raw, end_raw, actual_total_hours):
    """Tách giờ ngày/đêm dựa trên tỷ lệ hiện diện (Khung đêm 22:00 - 06:00)"""
    try:
        t_start, t_end = parse_time(start_raw), parse_time(end_raw)
        d1 = datetime.combine(date.today(), t_start)
        d2 = datetime.combine(date.today(), t_end)
        if d2 <= d1: d2 += timedelta(days=1)
        
        total_presence_mins = (d2 - d1).total_seconds() / 60
        if total_presence_mins <= 0: return 0.0, 0.0

        night_mins = 0
        curr = d1
        step = 5 # Quét mỗi 5 phút
        while curr < d2:
            if curr.hour >= 22 or curr.hour < 6: night_mins += step
            curr += timedelta(minutes=step)
            
        night_ratio = min(night_mins / total_presence_mins, 1.0)
        actual_night = round(actual_total_hours * night_ratio, 2)
        actual_day = round(actual_total_hours - actual_night, 2)
        return actual_day, actual_night
    except: return 0.0, 0.0

def classify_day_type(dt):
    """Phân loại ngày: Lễ > Chủ Nhật > Thường"""
    d = dt.date()
    if d in OFFICIAL_HOLIDAYS: return "Lễ"
    if d in COMPENSATORY_SUNDAYS or dt.weekday() == 6: return "CN"
    return "Thường"

# ==========================================
# 3. XỬ LÝ DỮ LIỆU CHÍNH
# ==========================================

# Đọc file (Thay 'TANGCA.xlsx' bằng tên file của bạn)
path = "/content/drive/MyDrive/LUONGTHOIVUFOXLINK/INPUT.xlsx" 
df_raw = pd.read_excel(path, sheet_name='TANGCA')
df_clean = df_raw.copy()

# Chuẩn hóa ngày và phân loại ngay lập tức
df_clean['Ngày\ntăng ca'] = pd.to_datetime(df_clean['Ngày\ntăng ca'])
df_clean['Ngay_So'] = df_clean['Ngày\ntăng ca'].dt.day
df_clean['Loai_Ngay'] = df_clean['Ngày\ntăng ca'].apply(classify_day_type)

# Tách giờ Ngày/Đêm
df_clean[['Giờ_Ngày', 'Giờ_Đêm']] = df_clean.apply(
    lambda x: split_day_night_ratio(x['Giờ bắt đầu tăng ca'], x['Giờ kết thúc tăng ca'], x['Số giờ\ntăng ca']),
    axis=1, result_type='expand'
)

# Tạo nhãn cột mục tiêu để tí nữa sum cho nhanh (Ví dụ: B_Ngày_CN)
df_clean['Col_Target_Ngay'] = df_clean['Loại tăng ca'] + "_Ngày_" + df_clean['Loai_Ngay']
df_clean['Col_Target_Dem'] = df_clean['Loại tăng ca'] + "_Đêm_" + df_clean['Loai_Ngay']

# ==========================================
# 4. TỔNG HỢP 18 CỘT (PHẦN TỔNG KẾT)
# ==========================================

# Định nghĩa thứ tự cột chuẩn như ảnh Excel của bạn
types = ['A', 'N', 'B']
day_kinds = ['Thường', 'CN', 'Lễ']
times = ['Ngày', 'Đêm']
summary_headers = [f"{tp}_{tm}_{dk}" for tp in types for dk in day_kinds for tm in times]

# Tính toán tổng kết bằng cách gom nhóm (Tránh vòng lặp chậm)
# Gom theo Mã NV và Cột đích
sum_ngay = df_clean.groupby(['Mã\nnhân viên', 'Col_Target_Ngay'])['Giờ_Ngày'].sum().unstack(fill_value=0)
sum_dem = df_clean.groupby(['Mã\nnhân viên', 'Col_Target_Dem'])['Giờ_Đêm'].sum().unstack(fill_value=0)

# Tạo DataFrame tổng kết trống với đủ 18 cột
df_summary = pd.DataFrame(0.0, index=sum_ngay.index.union(sum_dem.index), columns=summary_headers)

# Đổ dữ liệu đã tính vào 18 cột (Nếu có dữ liệu thì ghi đè vào 0.0)
for col in summary_headers:
    if col in sum_ngay.columns: df_summary[col] += sum_ngay[col]
    if col in sum_dem.columns: df_summary[col] += sum_dem[col]

# Gán MultiIndex "Tổng kết" để ghép bảng
df_summary.columns = pd.MultiIndex.from_product([['Tổng kết'], df_summary.columns])

# ==========================================
# 5. TẠO BẢNG 31 NGÀY (PIVOT)
# ==========================================
idx_cols = ['Mã\nnhân viên', 'Tên\nnhân viên', 'Bộ phận']

# Tạo các bảng Pivot
p_total = df_clean.pivot_table(index=idx_cols, columns='Ngay_So', values='Số giờ\ntăng ca', aggfunc='sum')
p_type = df_clean.pivot_table(index=idx_cols, columns='Ngay_So', values='Loại tăng ca', aggfunc='first')
p_day = df_clean.pivot_table(index=idx_cols, columns='Ngay_So', values='Giờ_Ngày', aggfunc='sum')
p_night = df_clean.pivot_table(index=idx_cols, columns='Ngay_So', values='Giờ_Đêm', aggfunc='sum')

# Reindex đủ 31 ngày
days = list(range(1, 32))
df_31days = pd.concat({'Tổng Giờ': p_total, 'Loại': p_type, 'Ca Ngày': p_day, 'Ca Đêm': p_night}, axis=1).swaplevel(0, 1, axis=1)
df_31days = df_31days.reindex(columns=pd.MultiIndex.from_product([days, ['Tổng Giờ', 'Loại', 'Ca Ngày', 'Ca Đêm']]))

# QUAN TRỌNG: Đưa Mã NV, Tên NV, Bộ phận từ Index thành các cột bình thường
df_31days = df_31days.reset_index()

# ==========================================
# 6. GHÉP BẢNG VÀ XUẤT FILE (FIX MẤT CỘT THÔNG TIN)
# ==========================================

# 1. Làm phẳng tên cột bảng 31 ngày nhưng GIỮ NGUYÊN 3 cột thông tin đầu tiên
new_columns_31d = []
for col in df_31days.columns:
    if col[0] in idx_cols: # Nếu là cột Mã NV, Tên NV, Bộ phận
        new_columns_31d.append(col[0])
    else:
        new_columns_31d.append(f"Ngày {col[0]} - {col[1]}")
df_31days.columns = new_columns_31d

# 2. Làm phẳng tên cột bảng Tổng kết
df_summary_flat = df_summary.reset_index() # reset_index để có cột 'Mã\nnhân viên' dùng để merge
new_columns_summary = []
for col in df_summary_flat.columns:
    if col[0] == 'Tổng kết':
        new_columns_summary.append(f"Tổng kết - {col[1]}")
    else:
        new_columns_summary.append(col[0])
df_summary_flat.columns = new_columns_summary

# 3. Merge hai bảng dựa trên 'Mã\nnhân viên'
# Cần xóa bớt các cột trùng (Tên nhân viên, Bộ phận) trong df_summary_flat nếu có trước khi merge
cols_to_use = [c for c in df_summary_flat.columns if c == 'Mã\nnhân viên' or 'Tổng kết' in c]
df_final = pd.merge(
    df_31days, 
    df_summary_flat[cols_to_use], 
    on='Mã\nnhân viên', 
    how='left'
).fillna(0)

# 4. Sắp xếp lại thứ tự cột để đảm bảo: Thông tin NV -> 31 Ngày -> Tổng kết
info_cols = ['Mã\nnhân viên', 'Tên\nnhân viên', 'Bộ phận']
other_cols = [c for c in df_final.columns if c not in info_cols]
df_final = df_final[info_cols + other_cols]

# 5. Xuất file
output_path = "/content/drive/MyDrive/LUONGTHOIVUFOXLINK/KET_QUA_CUOI_CUNG.xlsx"
df_final.to_excel(output_path, index=False)

print("--- HOÀN TẤT ---")
print("File 'BANG_TINH_CONG_HOAN_THIEN.xlsx' đã có đầy đủ Tên, Mã NV và Bộ phận.")