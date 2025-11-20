import pandas as pd
import sys
import os

# --- CẤU HÌNH MẶC ĐỊNH ---
# Để thuận tiện cho việc test nhanh, bạn có thể sửa hard-code ở đây
# Nhưng flow chính vẫn sẽ hỏi người dùng nhập vào.
DEFAULT_FILE = "du_lieu_lop_hoc.xlsx"

def clean_input_coord(prompt_text):
    """Hàm ép người dùng nhập số nguyên hợp lệ"""
    while True:
        try:
            val = int(input(prompt_text))
            if val < 0:
                print("Vui lòng nhập số không âm.")
                continue
            return val
        except ValueError:
            print("❌ Lỗi: Phải nhập số nguyên. Thử lại.")

def parse_names(cell_val):
    """
    Phân tích chuỗi tên sinh viên.
    Xử lý các trường hợp: 'Nguyen A;; Nguyen B', '  Nguyen C ', NaN
    """
    if pd.isna(cell_val):
        return set()
    
    val_str = str(cell_val)
    if not val_str.strip():
        return set()
        
    # Tách chuỗi bằng dấu ;
    parts = val_str.split(';')
    
    # Dùng Set để tự động loại bỏ trùng lặp (nếu sinh viên nhập tên 2 lần)
    # clean_name sẽ không chứa chuỗi rỗng
    clean_names = {p.strip() for p in parts if p.strip()}
    
    return clean_names

def main():
    os.system('cls' if os.name == 'nt' else 'clear')
    print("="*60)
    print("   CHƯƠNG TRÌNH TÌM LỊCH HỌC CHUNG (PYTHON ANALYZER)")
    print("="*60)

    # 1. NHẬP FILE
    file_path = input(f"Nhập tên file Excel [{DEFAULT_FILE}]: ").strip()
    if not file_path:
        file_path = DEFAULT_FILE
    
    if not os.path.exists(file_path):
        print(f"❌ Lỗi: File '{file_path}' không tồn tại!")
        return

    print(f">>> Đang đọc file {file_path}...")
    try:
        df_raw = pd.read_excel(file_path, header=None)
    except Exception as e:
        print(f"❌ Lỗi đọc file: {e}")
        print("Hãy chắc chắn bạn đã cài thư viện: pip install pandas openpyxl")
        return

    # 2. CẤU HÌNH THÔNG SỐ
    print("\n--- CẤU HÌNH DỮ LIỆU ---")
    try:
        total_students = int(input("Tổng số sinh viên lớp (VD: 40): "))
        if total_students <= 0:
            print("❌ Số sinh viên phải lớn hơn 0!")
            return
    except ValueError:
        print("❌ Lỗi nhập số lượng sinh viên.")
        return

    print("\n[HƯỚNG DẪN TỌA ĐỘ]")
    print("Mở file Excel lên và xác định vùng dữ liệu CHÍNH (chỉ chứa ô sinh viên điền).")
    print("Lưu ý: Cột A là 0, Cột B là 1... Dòng 1 là 0, Dòng 2 là 1...")
    print("-" * 40)
    
    print("💡 Gợi ý nếu dùng file giả lập: Start Row=1, End Row=11, Start Col=1, End Col=6")
    
    start_row = clean_input_coord("Hàng bắt đầu (Start Row Index): ")
    end_row = clean_input_coord("Hàng kết thúc (End Row Index): ")
    start_col = clean_input_coord("Cột bắt đầu (Start Col Index): ")
    end_col = clean_input_coord("Cột kết thúc (End Col Index): ")

    # Validation tọa độ
    if end_row < start_row:
        print("❌ Lỗi: Hàng kết thúc phải >= Hàng bắt đầu!")
        return
    if end_col < start_col:
        print("❌ Lỗi: Cột kết thúc phải >= Cột bắt đầu!")
        return
    
    max_row = df_raw.shape[0] - 1
    max_col = df_raw.shape[1] - 1
    if end_row > max_row or end_col > max_col:
        print(f"❌ Lỗi: Tọa độ vượt quá kích thước file (Max Row: {max_row}, Max Col: {max_col})!")
        return

    # 3. XỬ LÝ DỮ LIỆU
    print("\n>>> Đang phân tích...")
    
    single_results = []
    consecutive_results = []
    
    # Dictionary lưu danh sách sinh viên tại mỗi tọa độ (r, c)
    # Key: (row_index_relative, col_index_relative) -> Value: Set of names
    cell_student_map = {}

    # Cắt vùng dữ liệu quan tâm (Slice)
    # +1 ở end index vì Python slicing không lấy cận trên
    try:
        working_df = df_raw.iloc[start_row : end_row + 1, start_col : end_col + 1]
    except Exception as e:
        print(f"❌ Lỗi cắt vùng dữ liệu (kiểm tra lại tọa độ): {e}")
        return

    rows_count = working_df.shape[0]
    cols_count = working_df.shape[1]

    # Duyệt từng ô
    for r in range(rows_count):
        for c in range(cols_count):
            cell_val = working_df.iloc[r, c]
            students_set = parse_names(cell_val)
            
            count = len(students_set)
            
            # Tính lại tọa độ Excel thực tế để in ra (A1, B2...)
            real_r = start_row + r + 1 
            real_c_char = chr(65 + start_col + c) # 0->A, 1->B
            coord_label = f"{real_c_char}{real_r}"

            # Lưu kết quả
            cell_student_map[(r, c)] = students_set
            
            single_results.append({
                "coord": coord_label,
                "count": count,
                "percent": (count / total_students) * 100,
                "debug_r": r, # Dùng để sort thứ cấp nếu cần
                "debug_c": c
            })

    # 4. XỬ LÝ TÌM CẶP LIÊN TIẾP (CONSECUTIVE)
    # Duyệt theo cột (Thứ), sau đó duyệt theo hàng (Tiết)
    for c in range(cols_count):
        for r in range(rows_count - 1): # Chỉ chạy đến áp chót
            set_current = cell_student_map[(r, c)]
            set_next = cell_student_map[(r+1, c)]
            
            # Phép giao (Intersection): Tìm người có mặt ở cả 2 tiết
            common_students = set_current.intersection(set_next)
            common_count = len(common_students)
            
            # Label tọa độ
            coord_1 = f"{chr(65 + start_col + c)}{start_row + r + 1}"
            coord_2 = f"{chr(65 + start_col + c)}{start_row + r + 2}"
            
            consecutive_results.append({
                "pair": f"{coord_1} & {coord_2}",
                "count": common_count,
                "percent": (common_count / total_students) * 100
            })

    # 5. HIỂN THỊ KẾT QUẢ (REPORT)
    
    # Sort giảm dần theo số lượng
    top_single = sorted(single_results, key=lambda x: x['count'], reverse=True)[:10]
    top_consecutive = sorted(consecutive_results, key=lambda x: x['count'], reverse=True)[:2]

    print("\n" + "█"*60)
    print(f"📊 KẾT QUẢ PHÂN TÍCH (Lớp: {total_students} SV)")
    print("█"*60)

    print("\n🏆 TOP 10 KHUNG GIỜ ĐƠN TỐT NHẤT:")
    print(f"{'Hạng':<5} | {'Tọa độ':<10} | {'Số lượng':<10} | {'Tỷ lệ':<10}")
    print("-" * 45)
    for i, item in enumerate(top_single, 1):
        icon = "✅" if item['percent'] >= 85 else "  "
        print(f"#{i:<4} | {item['coord']:<10} | {item['count']:>2}/{total_students:<2}    | {item['percent']:>5.1f}% {icon}")

    print("\n🏆 TOP 2 CẶP GIỜ LIÊN TIẾP (Học 2 tiết liền):")
    print(f"{'Hạng':<5} | {'Cặp Tọa độ':<15} | {'Số lượng chung':<15} | {'Tỷ lệ':<10}")
    print("-" * 55)
    for i, item in enumerate(top_consecutive, 1):
        icon = "🌟" if item['percent'] >= 85 else "  "
        print(f"#{i:<4} | {item['pair']:<15} | {item['count']:>2}/{total_students:<2}        | {item['percent']:>5.1f}% {icon}")

    print("\n" + "="*60)
    if top_consecutive and top_consecutive[0]['percent'] >= 85:
        print(f"✅ KẾT LUẬN: Nên chọn lịch {top_consecutive[0]['pair']} ({top_consecutive[0]['percent']:.1f}%)")
    elif top_single and top_single[0]['percent'] >= 85:
        print(f"✅ KẾT LUẬN: Nên chọn lịch đơn {top_single[0]['coord']} ({top_single[0]['percent']:.1f}%)")
    else:
        print("⚠️  KẾT LUẬN: Khó tìm lịch chung tối ưu. Hãy cân nhắc chọn top cao nhất.")
    print("="*60)

if __name__ == "__main__":
    main()