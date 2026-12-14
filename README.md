# Text-Analysis
Báo cáo học phần môn Lập trình Python cơ bản nhóm 6. Học viện Công nghệ Bưu chính Viễn Thông

## 1. Giới thiệu

Text Analyzer là dự án Python được phát triển nhằm hỗ trợ người dùng phân tích nội dung văn bản thông qua các phương pháp xử lý chuỗi, thống kê dữ liệu và trực quan hóa.

Ứng dụng cho phép nhập văn bản trực tiếp hoặc đọc nội dung từ các tệp TXT, DOCX và PDF. Sau khi xử lý, chương trình cung cấp các thông tin thống kê, tần suất xuất hiện của từ, dự đoán ngôn ngữ và một số chỉ số đánh giá đặc điểm văn bản.

## 2. Chức năng chính

### 2.1. Đọc và trích xuất văn bản
- Nhập văn bản trực tiếp trên giao diện.
- Đọc tệp TXT, DOCX và PDF.
- Hỗ trợ nhận diện encoding của tệp TXT.

### 2.2. Xử lý và làm sạch dữ liệu
- Chuyển văn bản về chữ thường.
- Tách từ bằng biểu thức chính quy (Regular Expression).
- Loại bỏ các ký tự không cần thiết.
- Tùy chọn lọc từ nối trong quá trình phân tích.

### 2.3. Thống kê văn bản
- Tổng số từ.
- Số lượng từ độc nhất.
- Độ dài từ trung bình (Mean).
- Độ dài từ trung vị (Median).
- Độ dài từ lớn nhất và nhỏ nhất.
- Thống kê tần suất xuất hiện của từ.
- Xác định các từ xuất hiện thường xuyên nhất.

### 2.4. Phân tích và đánh giá
- Dự đoán ngôn ngữ văn bản dựa trên tỷ lệ từ tiếng Anh và tổng số từ hợp lệ.
- Ước tính thời gian đọc.
- Ước tính thời gian thuyết trình.
- Tính toán chỉ số Type-Token Ratio (TTR).
- Đánh giá mức độ phức tạp từ vựng (TCPL).

### 2.5. Tra cứu từ vựng
- Tra cứu từ đơn.
- Tra cứu cụm từ.
- Đếm số lần xuất hiện.
- Đánh dấu trực tiếp các vị trí tìm thấy trong văn bản.

### 2.6. Xuất báo cáo
- Xuất báo cáo thống kê dưới định dạng CSV.
- Xuất biểu đồ tần suất từ dưới định dạng PNG hoặc JPG.
- Tùy chỉnh số lượng từ hiển thị trên bảng thống kê và biểu đồ.

## 3. Công nghệ sử dụng

| Công nghệ / Thư viện | Vai trò |
|---|---|
| Python | Ngôn ngữ lập trình chính |
| PyQt5 | Xây dựng giao diện đồ họa |
| NumPy | Xử lý và tính toán dữ liệu |
| Matplotlib | Trực quan hóa dữ liệu |
| Regular Expression | Phân tích và tách từ |
| python-docx | Đọc tệp Word |
| pypdf | Đọc tệp PDF |
| chardet | Nhận diện encoding |

## 4. Cấu trúc dự án

```text
Text-Analyzer/
│
├── final.py
├── linking_verb.txt
├── requirements.txt
├── README.md
│
└── .gitignore
```

Trong đó:

- `final.py`: Chứa mã nguồn chính của ứng dụng.
- `linking_verb.txt`: Danh sách từ nối phục vụ chức năng lọc từ nối.
- `requirements.txt`: Danh sách thư viện cần thiết.
- `README.md`: Tài liệu giới thiệu và hướng dẫn sử dụng.
## 5. Cài đặt và sử dụng

### Yêu cầu hệ thống

- Python đã được cài đặt.
- Git không bắt buộc để chạy ứng dụng.
- Hệ điều hành Windows được khuyến nghị.

### Bước 1: Clone repository

```bash
git clone https://github.com/USERNAME/Text-Analysis.git
```

Thay `USERNAME` bằng tên tài khoản GitHub của bạn.

### Bước 2: Di chuyển vào thư mục dự án

```bash
cd Text-Analysis
```

### Bước 3: Cài đặt thư viện

```bash
pip install -r requirements.txt
```

### Bước 4: Khởi chạy chương trình

```bash
python phan_tich_van_ban.py
```

**Lưu ý:** Tệp `linking_verb.txt` cần được đặt cùng thư mục với `phan_tich_van_ban.py` để sử dụng đầy đủ chức năng lọc từ nối.


## 6. Tác giả

**Trịnh Minh Đạt**, 
**Trịnh Tuấn Kiệt**, 
**Nguyễn Vũ Thiên Triều**, 
**Ngô Đại Nguyên**, 
**Lê Vĩnh Khang**. 
Dự án được thực hiện trong quá trình học tập và nghiên cứu lập trình Python tại *Học viện Công nghệ Bưu chính Viễn Thông - Phân hiệu TPHCM*
**Lê Vĩnh Khang**
Dự án được thực hiện trong quá trình học tập và nghiên cứu lập trình Python tại *Học viện Công nghệ Bưu chính Viễn Thông - Phân hiệu TPHCM*
**Lê Vĩnh Khang**

Dự án được thực hiện trong quá trình học tập và nghiên cứu lập trình Python tại Học viện Công nghệ Bưu chính Viễn Thông - Phân hiệu TPHCM
