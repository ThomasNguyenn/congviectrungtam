# Hướng Dẫn Sử Dụng Tool Tạo Phiếu Điểm IELTS Hàng Loạt

Công cụ Python giúp tạo hàng loạt ảnh **Phiếu Thông Báo Kết Quả IELTS** (độ phân giải `1080 × 1510 px`, định dạng `.png`) từ danh sách Excel, tự động chèn logo Scots English, tính điểm Overall chuẩn IELTS và xuất file theo tên từng học sinh.

---

## 1. Cấu trúc thư mục

```text
Công việc trung tâm/
├── LogoScotsEnglish (1)-01.png      # File logo gốc (tự động nhận diện)
└── tool_phieu_diem_ielts/
    ├── .venv/                       # Môi trường Python đã cài sẵn thư viện
    ├── tao_phieu_diem.py            # Script chính tạo ảnh phiếu điểm
    ├── tao_excel_mau.py             # Script tạo lại file Excel mẫu nếu cần
    ├── danh_sach_mau.xlsx           # File Excel mẫu có sẵn để nhập liệu
    ├── requirements.txt             # Danh sách thư viện (pillow, openpyxl)
    ├── HUONG_DAN_SU_DUNG.md         # File hướng dẫn này
    └── output/                      # Thư mục mặc định chứa ảnh PNG xuất ra
```

---

## 2. Cài đặt (chỉ làm lần đầu nếu chuyển sang máy khác)

Trên máy hiện tại, môi trường `.venv` đã được cài sẵn đầy đủ thư viện. Nếu bạn mang thư mục này sang máy khác:

**macOS / Linux:**
```bash
cd tool_phieu_diem_ielts
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

**Windows (PowerShell / CMD):**
```powershell
cd tool_phieu_diem_ielts
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

---

## 3. Chuẩn bị file Excel (`.xlsx`)

Bạn có thể copy file `danh_sach_mau.xlsx` để sửa hoặc dùng file Excel sẵn có của trung tâm. Tool tự động nhận diện tiêu đề cột (không phân biệt chữ hoa/thường hay dấu tiếng Việt):

| Cột trong Excel | Tên cột được hỗ trợ | Bắt buộc? | Ghi chú |
| :--- | :--- | :---: | :--- |
| **STT** | `STT`, `No`, `Số thứ tự`, `#` | Không | Nếu bỏ trống, tool tự đánh số `1, 2, 3...` |
| **Họ và tên** | `Họ và tên`, `Họ tên`, `Tên học sinh`, `Name` | **Có** | Tự động chuyển thành **IN HOA**; tên dài tự thu nhỏ vừa 1 dòng |
| **Listening** | `Listening`, `Nghe`, `L` | Không | Chấp nhận `4.5` hoặc `4,5`; để trống hoặc `-` hiển thị `-` |
| **Reading** | `Reading`, `Đọc`, `R` | Không | Chấp nhận `4.5` hoặc `4,5`; để trống hoặc `-` hiển thị `-` |
| **Writing** | `Writing`, `Viết`, `W` | Không | Chấp nhận `4.5` hoặc `4,5`; để trống hoặc `-` hiển thị `-` |
| **Speaking** | `Speaking`, `Nói`, `S` | Không | Chấp nhận `4.5` hoặc `4,5`; để trống hoặc `-` hiển thị `-` |
| **Overall** | `Overall`, `Tổng`, `Điểm tổng`, `Band`, `OA` | Không | Nếu có giá trị → lấy đúng từ Excel. Nếu **bỏ trống** → tự tính theo chuẩn IELTS |
| **Ngày thi** | `Ngày thi`, `Ngày`, `Date` | Không | Nếu có giá trị ở dòng nào thì ưu tiên dùng ngày đó cho học sinh đó |

### Quy tắc tự động tính điểm Overall chuẩn IELTS
Khi cột `Overall` để trống và đủ cả 4 kỹ năng:
$$\text{Overall} = \text{Làm tròn về bội số } 0.5 \text{ gần nhất của } \frac{L + R + W + S}{4}$$
* Phần thập phân `.125` làm tròn xuống `.0` (vd: `4.125` → `4.0`)
* Phần thập phân `.25` làm tròn lên `.5` (vd: `6.25` → `6.5`)
* Phần thập phân `.75` làm tròn lên `.0` kế tiếp (vd: `5.75` → `6.0`)
* Nếu thiếu bất kỳ kỹ năng nào (ô trống/`-`/`N/A`/`Vắng`), `Overall` hiển thị `-`.

---

## 4. Các cách chạy công cụ

Mở Terminal tại thư mục `tool_phieu_diem_ielts`:

```bash
cd "/Users/minhduc/Công việc trung tâm/tool_phieu_diem_ielts"
```

### Cách 1: Tạo hàng loạt từ file Excel (Khuyên dùng)
```bash
.venv/bin/python tao_phieu_diem.py --excel danh_sach_mau.xlsx --date "28/11/2026" --event "IELTS DAY" --out output
```

> **Trên Windows** thay `.venv/bin/python` bằng `.venv\Scripts\python.exe`.

**Các tham số tùy chọn:**
* `--excel`: Đường dẫn file Excel (`.xlsx`)
* `--sheet`: Tên sheet cụ thể nếu file Excel có nhiều sheet (mặc định đọc sheet đầu tiên)
* `--date`: Ngày thi chung cho cả đợt, vd `"28/11/2026"` (mặc định lấy ngày hôm nay)
* `--event`: Tên sự kiện góc trên trái, mặc định `"IELTS DAY"` (vd đổi thành `"MOCK TEST"` hoặc `"IELTS TRIAL"`)
* `--out`: Thư mục lưu ảnh xuất ra (mặc định là `output`)
* `--logo`: Đường dẫn file logo `.png` nếu muốn đổi logo khác
* `--font`: Đường dẫn file font `.ttf`/`.otf` nếu muốn đổi kiểu chữ khác

### Cách 2: Chế độ hỏi đáp từng bước (không cần nhớ câu lệnh)
Chỉ cần chạy:
```bash
.venv/bin/python tao_phieu_diem.py
```
Tool sẽ lần lượt hỏi bạn:
1. Đường dẫn file Excel (nhấn `Enter` để dùng ngay `danh_sach_mau.xlsx`)
2. Tên sự kiện góc trên trái (nhấn `Enter` để dùng `IELTS DAY`)
3. Ngày thi chung (`dd/mm/yyyy`)
4. Thư mục lưu ảnh đầu ra (nhấn `Enter` để dùng `output`)

### Cách 3: Tạo nhanh cho 1 học sinh lẻ (không cần file Excel)
```bash
.venv/bin/python tao_phieu_diem.py \
  --name "Đặng Dương Phương Thảo" \
  --date "28/11/2026" \
  --listening 3.0 \
  --reading 4.5 \
  --writing 4.0 \
  --speaking 5.0 \
  --overall 4.0
```
*(Có thể bỏ `--overall` để tool tự tính từ 4 kỹ năng.)*

---

## 5. Quy tắc đặt tên file đầu ra

Ảnh xuất ra được lưu dạng `.png` theo cấu trúc **`STT_HoTen.png`** (tự bỏ dấu tiếng Việt, giữ chữ cái in hoa đầu mỗi từ để gửi Zalo/Email không bị lỗi tên file):

* `01_Dang_Duong_Phuong_Thao.png`
* `02_Nguyen_Tran_Minh_Khoi.png`
* `03_Tran_Nguyen_Hoang_Phuong_Anh_Thu.png`
* `04_Le_Quoc_Bao.png`

---

## 6. Khắc phục lỗi thường gặp

* **Lỗi `Không tìm thấy cột 'Họ và tên'`:** Kiểm tra lại dòng tiêu đề của file Excel (phải nằm trong 10 dòng đầu) và đảm bảo cột tên có tiêu đề là `Họ và tên` hoặc `Họ tên`.
* **Lỗi `Không tìm thấy file logo`:** Đặt file `LogoScotsEnglish (1)-01.png` cùng thư mục với `tao_phieu_diem.py` (hoặc thư mục cha), hay truyền trực tiếp `--logo "duong/dan/logo.png"`.
* **Lỗi `Không tìm thấy font serif đậm phù hợp`:** Tải một font serif hỗ trợ tiếng Việt (như `Times New Roman Bold.ttf` hoặc `Lora-Bold.ttf`) rồi truyền `--font "duong/dan/font.ttf"`, hoặc đặt file font vào thư mục `tool_phieu_diem_ielts/fonts/`.
* **Điểm bị hiển thị `-` dù đã nhập công thức trong Excel:** Hãy mở file Excel, nhấn `Cmd + S` (macOS) hoặc `Ctrl + S` (Windows) để Excel lưu lại giá trị đã tính của công thức trước khi chạy script.
