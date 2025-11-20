import pandas as pd
import random
import os

# --- CẤU HÌNH GIẢ LẬP ---
TOTAL_STUDENTS = 40
OUTPUT_FILE = "du_lieu_lop_hoc.xlsx"

# Danh sách sinh viên giả
STUDENT_NAMES = [f"SinhVien_{i:02d}" for i in range(1, TOTAL_STUDENTS + 1)]

# Cấu trúc thời khóa biểu (Header)
DAYS = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7"]
SLOTS = [f"Tiết {i}" for i in range(1, 12)] # Tiết 1 đến 11

def generate_dirty_data(names_list):
    """
    Hàm biến đổi dữ liệu sạch thành dữ liệu 'bẩn' để test khả năng lọc lỗi.
    Ví dụ: "A; B" -> "A;; B " (thêm dấu ; thừa và khoảng trắng)
    """
    if not names_list:
        return ""
    
    raw_str = ";".join(names_list)
    
    # Tỉ lệ 30% sẽ bị làm bẩn dữ liệu
    if random.random() < 0.3:
        dirty_parts = []
        for name in names_list:
            # Thêm khoảng trắng ngẫu nhiên
            if random.random() < 0.5:
                name = f" {name} "
            dirty_parts.append(name)
        
        # Join với dấu ; và thêm dấu ; thừa ngẫu nhiên
        raw_str = ";".join(dirty_parts)
        if random.random() < 0.3:
            raw_str = raw_str.replace(";", ";;", random.randint(1, 3))
    
    return raw_str

def main():
    print(f">>> Đang tạo dữ liệu giả lập cho {TOTAL_STUDENTS} sinh viên...")
    
    # Tạo ma trận dữ liệu rỗng
    # Index = Tiết, Columns = Thứ
    data = {day: [] for day in DAYS}
    
    for slot_idx, slot in enumerate(SLOTS):
        for day in DAYS:
            # Logic Random:
            # - 10% cơ hội: Cả lớp rảnh (Để test thuật toán tìm ra cái này)
            # - 20% cơ hội: Lớp vắng tanh
            # - 70% cơ hội: Random ngẫu nhiên
            
            chosen_ones = []
            
            # Hack: Giả sử Thứ 4 Tiết 3 và Tiết 4 là giờ vàng (Cả lớp rảnh)
            if day == "Thứ 4" and slot in ["Tiết 3", "Tiết 4"]:
                chosen_ones = STUDENT_NAMES # 100% sinh viên
            elif random.random() < 0.1:
                # Random một số lượng lớn sinh viên rảnh (35-40 người)
                k = random.randint(35, TOTAL_STUDENTS)
                chosen_ones = random.sample(STUDENT_NAMES, k)
            else:
                # Random lác đác
                k = random.randint(0, 20)
                chosen_ones = random.sample(STUDENT_NAMES, k)
            
            # Tạo string dữ liệu (có thể chứa lỗi formatting)
            cell_value = generate_dirty_data(chosen_ones)
            data[day].append(cell_value)

    # Tạo DataFrame
    df = pd.DataFrame(data, index=SLOTS)
    
    # Thêm cột Index tên Tiết vào đầu cho giống Excel thật
    df.insert(0, "Tiết Học", SLOTS)
    
    # Lưu ra Excel
    try:
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"✅ Đã tạo file thành công: {OUTPUT_FILE}")
        print("File này mô phỏng dữ liệu Google Sheets tải về.")
        print(f"- Cột A (Index 0): Tên Tiết")
        print(f"- Cột B-G (Index 1-6): Các Thứ trong tuần")
        print(f"- Dữ liệu chứa tên sinh viên ngăn cách bởi dấu chấm phẩy (;)")
    except Exception as e:
        print(f"❌ Lỗi khi lưu file: {e}")

if __name__ == "__main__":
    main()