# 📚 Công Cụ Tìm Lịch Học Chung (Class Schedule Finder)

> Dành cho Giảng viên và Ban cán sự lớp để tìm ra khung giờ rảnh chung tối ưu nhất từ file khảo sát.

## 📋 Mục lục

- [Yêu cầu hệ thống](#yêu-cầu-hệ-thống)
- [Cài đặt](#cài-đặt)
- [Cách sử dụng](#cách-sử-dụng)
- [Logic chương trình](#logic-chương-trình)
- [Cấu trúc dự án](#cấu-trúc-dự-án)

---

## 💻 Yêu cầu hệ thống

- **Python 3.7+** đã được cài đặt
- Thư viện Python: `pandas` và `openpyxl`

## 🚀 Cài đặt

Mở Terminal (hoặc PowerShell/CMD) và chạy lệnh sau để cài thư viện:

```bash
pip install pandas openpyxl
```

## 📖 Cách sử dụng

### Bước 1: Tạo dữ liệu giả lập (Nếu chưa có file thật)

Nếu bạn muốn test thử chương trình, hãy chạy script tạo dữ liệu giả lập. Nó sẽ tạo ra file `du_lieu_lop_hoc.xlsx` với dữ liệu của 40 sinh viên, bao gồm cả dữ liệu "bẩn" (sai format) để kiểm thử.

```bash
python generate_mock_data.py
```

**Kết quả:** File `du_lieu_lop_hoc.xlsx` được tạo với:
- 40 sinh viên giả lập
- Dữ liệu từ Thứ 2 đến Thứ 7, Tiết 1-11
- **Giờ vàng giả lập:** Thứ 4, Tiết 3-4 (100% sinh viên rảnh)
- Dữ liệu "bẩn" có chứa dấu `;` thừa và khoảng trắng

### Bước 2: Chạy phân tích

Chạy script chính để phân tích file Excel:

```bash
python schedule_analyzer.py
```

### Bước 3: Nhập thông số

Chương trình sẽ hỏi các thông số. Nếu bạn dùng file giả lập ở **Bước 1**, hãy nhập như sau:

| Thông số | Giá trị gợi ý | Giải thích |
|----------|---------------|------------|
| **Tên file** | *(Enter)* | Dùng mặc định `du_lieu_lop_hoc.xlsx` |
| **Tổng số sinh viên** | `40` | Số sinh viên trong lớp |
| **Hàng bắt đầu** | `1` | Dòng 0 là Header, dòng 1 là Tiết 1 |
| **Hàng kết thúc** | `11` | Tiết 11 (cuối cùng) |
| **Cột bắt đầu** | `1` | Cột B (Thứ 2) |
| **Cột kết thúc** | `6` | Cột G (Thứ 7) |

**Lưu ý tọa độ:**
- Cột A = 0, B = 1, C = 2...
- Dòng 1 (Excel) = 0, Dòng 2 = 1...

### Bước 4: Xem kết quả

Chương trình sẽ hiển thị:

✅ **Top 10 khung giờ đơn tốt nhất** (1 tiết)  
🌟 **Top 2 cặp giờ liên tiếp tốt nhất** (2 tiết liền)

Ví dụ output:

```
🏆 TOP 10 KHUNG GIỜ ĐƠN TỐT NHẤT:
Hạng  | Tọa độ     | Số lượng   | Tỷ lệ     
---------------------------------------------
#1    | D3         | 40/40      | 100.0% ✅
#2    | D4         | 40/40      | 100.0% ✅
#3    | C5         | 38/40      |  95.0% ✅

🏆 TOP 2 CẶP GIỜ LIÊN TIẾP:
#1    | D3 & D4    | 40/40      | 100.0% 🌟
```

---

## 🧠 Logic chương trình

### 1. Làm sạch dữ liệu
- Tự động loại bỏ khoảng trắng thừa
- Xử lý dấu chấm phẩy thừa (`;;`)
- Loại bỏ tên trùng lặp (dùng `set`)

### 2. Tính toán

#### Giờ đơn (Single Slot)
- Đếm số lượng sinh viên có tên trong mỗi ô
- Tính phần trăm so với tổng số sinh viên

#### Giờ đôi (Consecutive Slots)
- Tìm **giao** (Intersection) của tập hợp sinh viên giữa Tiết `i` và Tiết `i+1`
- Chỉ tính những sinh viên rảnh **cả 2 tiết liền**
- Ví dụ: Nếu A rảnh Tiết 3, B rảnh Tiết 4 → Không tính. Chỉ tính nếu cả A và B đều rảnh cả 2 tiết.

### 3. Kết quả
- Hiển thị **Top 10** khung giờ đơn tốt nhất (sắp xếp theo % giảm dần)
- Hiển thị **Top 2** cặp giờ liên tiếp tốt nhất
- **Highlight** (✅/🌟) nếu tỷ lệ ≥ 85%

---

## 📁 Cấu trúc dự án

```
d:\My_project\
├── schedule_analyzer.py      # Script phân tích chính
├── generate_mock_data.py     # Script tạo dữ liệu giả lập
├── README.md                 # Hướng dẫn sử dụng
└── du_lieu_lop_hoc.xlsx      # File dữ liệu (tự động tạo)
```

---

## ⚠️ Lưu ý

1. **File Excel thật:** Khi dùng file từ Google Sheets, hãy tải về dạng `.xlsx`
2. **Tọa độ:** Kiểm tra kỹ tọa độ vùng dữ liệu (bỏ qua header và cột index)
3. **Encoding:** File Excel nên dùng UTF-8 để hiển thị tiếng Việt đúng

---

## 📞 Hỗ trợ

Nếu gặp lỗi, hãy kiểm tra:
- ✅ Đã cài đặt `pandas` và `openpyxl`
- ✅ File Excel tồn tại và không bị hỏng
- ✅ Tọa độ nhập vào hợp lệ (không vượt quá kích thước file)

---

**Phát triển bởi:** Python Script  
**Phiên bản:** 1.0  
**Ngôn ngữ:** Python 3.x