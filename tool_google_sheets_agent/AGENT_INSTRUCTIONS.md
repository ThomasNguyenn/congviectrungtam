# Hướng Dẫn AI Agent Sử Dụng `sheets_tool.py`

Tài liệu vận hành trực tiếp cho AI Agent khi xử lý yêu cầu đọc/ghi Google Sheets học sinh trong thư mục Drive (`1_l1Q64Mg3t1ytNXiFbm0Xanqw4IvJYsZ`).

---

## 1. Quy trình bắt buộc 4 bước

Mỗi khi nhận yêu cầu từ người dùng, thực hiện đúng thứ tự 4 bước sau:

### Bước 1 — Parse yêu cầu người dùng
Trích xuất 4 thành phần từ câu lệnh của người dùng:
1. **Hành động (`command`)**:
   - Xem danh sách tab / cấu trúc file → `info`
   - Đọc nội dung ô / bảng → `read`
   - Thêm dòng mới vào cuối bảng → `append` (`values.append`)
   - Sửa / ghi đè một vùng ô xác định → `update` (`values.update`)
   - Xem danh sách học sinh / cập nhật danh sách từ Drive → `list` / `sync`
2. **Đối tượng học sinh (`--student` hoặc `--spreadsheet-id`)**: tên học sinh hoặc `"Checking Note Tổng Hợp"`.
3. **Vùng A1 (`--range`)**:
   - Với `update`: **bắt buộc phải có** tọa độ cụ thể (vd: `'Trang tính1'!A2:J2`). Nếu người dùng không nêu vùng → **dừng lại hỏi người dùng**, không đoán vùng để ghi đè.
   - Với `append`: nên chỉ định tab (vd: `'Trang tính1'!A1`). Nếu bỏ trống, tool tự ghi vào tab đầu tiên.
   - Với `read`: truyền vùng cụ thể hoặc `--all-sheets` để đọc hết các tab.
4. **Dữ liệu (`--values`)** (với `append` / `update`):
   - Bắt buộc chuyển sang **JSON mảng 2 chiều** `[[cột_1, cột_2, ...]]`, mỗi phần tử con là 1 dòng.
   - Ví dụ 1 dòng: `'[["06/12/2026", "Đức", "Reading", "Unit 5"]]'`
   - Ví dụ 2 dòng: `'[["06/12/2026", "Đức", "Reading"], ["07/12/2026", "Đức", "Writing"]]'`
   - Nếu dữ liệu chứa nhiều dấu nháy/xuống dòng, ghi ra file JSON tạm và truyền `--values-file <path>`.

> **Quy tắc báo lỗi sớm:** Nếu yêu cầu thiếu tên học sinh, thiếu nội dung cần ghi (với `append`/`update`), thiếu vùng cụ thể (với `update`), hoặc dữ liệu không thể parse thành bảng hợp lệ → **KHÔNG chạy lệnh ghi**, báo thẳng cho người dùng biết thiếu/sai trường nào để họ bổ sung.

---

### Bước 2 — Xác thực học sinh & định tuyến `Checking Note Tổng Hợp`
Trước khi ghi dữ liệu cho một học sinh, **luôn chạy `resolve` trước**:

```bash
python3 sheets_tool.py resolve --student "<Tên học sinh>"
```

Xử lý kết quả trả về:
- `"ok": true` → Học sinh có trong danh sách 32 bạn. Dùng đúng `--student "<Tên>"` để thực thi ở Bước 3.
- `"code": "AMBIGUOUS_STUDENT"` → Tên khớp nhiều học sinh (vd chỉ gõ `"Ngọc"`). **Dừng lại**, liệt kê danh sách `details.candidates` để người dùng chọn đúng người.
- `"code": "STUDENT_NOT_FOUND"` →
  - Kiểm tra `details.possible_typo_suggestions`. Nếu có tên gần giống (nghi người dùng gõ nhầm chính tả) → **dừng lại xác nhận** với người dùng xem có phải tên gợi ý không.
  - Nếu chắc chắn là học sinh **không có trong danh sách 32 bạn** → chuyển hướng sang file **`Checking Note Tổng Hợp`** (`12MiBw_RMGL4pF8gYl4vGidQTrLcVuB1aOxOA2M57Sb8`) bằng cách thêm cờ **`--fallback`** khi gọi `append`/`update`, đồng thời **đưa tên học sinh vào nội dung dòng ghi** để không mất danh tính học sinh trong file dùng chung.

> **Cấu trúc cột hiện tại của `Checking Note Tổng Hợp` (tab `Trang tính1`):**
> `Bài` | `Ngày (dd/mm/yy)` | `Giáo viên` | `Kỹ năng` | `Nội dung bài học` | `Bài tập về nhà` | `Nhận xét khác` | `Giờ vào` | `Giờ ra` | `Thời lượng (h)`

---

### Bước 3 — Thực thi tool

Lệnh chuẩn (tất cả trả về JSON trên `stdout`, exit code `0` nếu thành công, `1` nếu lỗi):

```bash
python3 sheets_tool.py <command> [parameters...]
```

Nếu chưa chắc cấu trúc cột của file học sinh trước khi `append`/`update`:
1. Chạy `info` hoặc `read --range "'Trang tính1'!A1:Z5"` để xem tiêu đề cột hiện có.
2. (Tùy chọn) Chạy `append`/`update` với `--dry-run` để kiểm tra payload JSON trước khi ghi thật.
3. Chạy lệnh `append` hoặc `update` thật.

---

### Bước 4 — Báo cáo kết quả cho người dùng

Đọc JSON từ `stdout` và trả lời ngắn gọn, đủ thông tin:

**Khi `"ok": true`:**
- **Hành động**: Đọc / Thêm dòng (`values.append`) / Ghi đè (`values.update`) / Lấy thông tin
- **File đích**: `<target.name>` (`<target.url>`)
  - Nếu `target.routed_to_fallback == true`: **ghi rõ** *"Học sinh `<requested_student>` không có trong danh sách 32 bạn nên đã ghi vào file **Checking Note Tổng Hợp**."*
- **Vùng tác động**: `<data.updated_range>` (hoặc `<data.range>` khi đọc)
- **Thống kê**: số dòng (`updated_rows`), số ô (`updated_cells`), và tóm tắt nội dung đã đọc/ghi.

**Khi `"ok": false`:**
- Báo rõ `error.code`, nguyên nhân ngắn gọn từ `error.message`, và hướng xử lý cụ thể (xem bảng mã lỗi mục 4). **Không tự ý sửa dữ liệu hay đoán mò rồi ghi lại.**

---

## 2. Bảng tham số chi tiết theo từng lệnh

### Tham số dùng chung (mọi lệnh trừ `schema`)

| Tham số | Bắt buộc | Mặc định | Mô tả |
| :--- | :---: | :--- | :--- |
| `--credentials` | Không | `GOOGLE_APPLICATION_CREDENTIALS` hoặc `./service_account.json` | Đường dẫn file JSON key của Service Account |
| `--config` | Không | `./students_config.json` | File cấu hình danh sách học sinh |

### Tham số chọn file đích (dùng cho `resolve`, `info`, `read`, `append`, `update`)

| Tham số | Bắt buộc | Mô tả |
| :--- | :---: | :--- |
| `--student` | 1 trong 2 | Tên học sinh (hỗ trợ bỏ dấu/không phân biệt hoa thường), hoặc `"Checking Note Tổng Hợp"` |
| `--spreadsheet-id` | 1 trong 2 | Spreadsheet ID hoặc nguyên URL Google Sheets |
| `--fallback` | Không | Cờ boolean. Nếu bật và `--student` không thuộc 32 bạn → tự động định tuyến sang `Checking Note Tổng Hợp` |

### Chi tiết từng command

| Command | Tham số riêng | Bắt buộc | Mặc định | Mô tả |
| :--- | :--- | :---: | :--- | :--- |
| **`list`** | `--live` | Không | `false` | Liệt kê từ `students_config.json`; thêm `--live` để gọi trực tiếp Google Drive API |
| **`sync`** | *(chỉ tham số chung)* | — | — | Quét lại thư mục Drive và ghi đè `students_config.json` khi có thêm học sinh mới |
| **`resolve`** | *(tham số chọn đích)* | — | — | Kiểm tra khớp tên học sinh (không gọi Sheets API) |
| **`info`** | *(tham số chọn đích)* | — | — | Lấy tên file, URL, và danh sách tất cả tab (`title`, `sheet_id`, `row_count`, `column_count`) |
| **`read`** | `--range` | Không | Tab đầu tiên | Vùng A1 cần đọc, vd `"'Trang tính1'!A1:J50"` |
| | `--all-sheets` | Không | `false` | Đọc toàn bộ tất cả các tab của file |
| | `--render-option` | Không | `FORMATTED_VALUE` | `FORMATTED_VALUE` \| `UNFORMATTED_VALUE` \| `FORMULA` |
| **`append`** | `--values` hoặc `--values-file` | **Có** | — | Mảng 2 chiều JSON các dòng cần thêm vào cuối bảng |
| | `--range` | Không | `<Tab đầu>!A1` | Vùng bảng đích để append, vd `"'Trang tính1'!A1"` |
| | `--value-input-option` | Không | `USER_ENTERED` | `USER_ENTERED` (hiểu ngày/số/công thức) \| `RAW` (giữ nguyên chuỗi thô) |
| | `--insert-data-option` | Không | `INSERT_ROWS` | `INSERT_ROWS` (chèn dòng mới) \| `OVERWRITE` |
| | `--dry-run` | Không | `false` | Kiểm tra hợp lệ + target mà không ghi lên Google Sheets |
| **`update`** | `--range` | **Có** | — | Vùng A1 chính xác cần ghi đè, vd `"'Trang tính1'!A2:D2"` |
| | `--values` hoặc `--values-file` | **Có** | — | Mảng 2 chiều JSON dữ liệu ghi đè |
| | `--value-input-option` | Không | `USER_ENTERED` | `USER_ENTERED` \| `RAW` |
| | `--dry-run` | Không | `false` | Kiểm tra hợp lệ + target mà không ghi lên Google Sheets |
| **`schema`** | *(không)* | — | — | Xuất JSON Schema danh sách tool cho các Python Agent SDK (OpenAI/Gemini/Anthropic) |

---

## 3. Ví dụ thực thi chuẩn

```bash
# 1. Kiểm tra tên học sinh trước khi ghi
python3 sheets_tool.py resolve --student "Trần Diệu Huyền"

# 2. Lấy danh sách tab của file học sinh
python3 sheets_tool.py info --student "Bùi Duy Bách"

# 3. Đọc dữ liệu vùng A1:J20 của học sinh
python3 sheets_tool.py read --student "Hà Anh Khoa" --range "'Trang tính1'!A1:J20"

# 4. Append dòng mới (values.append) cho học sinh có trong danh sách
python3 sheets_tool.py append \
  --student "Nguyễn Bảo Ngọc" \
  --range "'Trang tính1'!A1" \
  --values '[["Buổi 1", "06/12/26", "Đức", "Reading", "Unit 5", "Làm Ex 3-4", "Tập trung tốt", "17:00", "19:00", 2]]'

# 5. Append cho học sinh KHÔNG có trong danh sách 32 bạn -> tự chuyển sang Checking Note Tổng Hợp
python3 sheets_tool.py append \
  --student "Phạm Bùi Nam Khánh" \
  --fallback \
  --range "'Trang tính1'!A1" \
  --values '[["Buổi 1", "06/12/26", "Tùng", "Reading", "Phạm Bùi Nam Khánh - Unit 2 Reading", "", "", "17:00", "19:00", 2]]'

# 6. Ghi đè vùng cụ thể (values.update)
python3 sheets_tool.py update \
  --student "Vũ Minh Châu" \
  --range "'Trang tính1'!E2:G2" \
  --values '[["Unit 6 Writing Task 1", "Viết lại body 1", "Tiến bộ rõ"]]'
```

### Dùng dạng Python module trong AI Agent framework

```python
from sheets_tool import GoogleSheetsAgentTool, TOOL_DEFINITIONS

tool = GoogleSheetsAgentTool(credentials_path="service_account.json")

info = tool.get_spreadsheet_info(student="Trần Diệu Huyền")
rows = tool.read_values(student="Trần Diệu Huyền", a1_range="'Trang tính1'!A1:J20")
res_append = tool.append_values(
    student="Trần Diệu Huyền",
    a1_range="'Trang tính1'!A1",
    values=[["1", "06/12/26", "Đức", "Writing", "Unit 3", "Bài tập 2", "Ổn", "19:00", "21:00", 2]],
)
res_update = tool.update_values(
    student="Trần Diệu Huyền",
    a1_range="'Trang tính1'!G2",
    values=[["Đã hoàn thành bài tập về nhà"]],
)
```

---

## 4. Bảng mã lỗi & cách AI Agent phản hồi

| `error.code` | Nguyên nhân | Hành động của AI Agent |
| :--- | :--- | :--- |
| `STUDENT_NOT_FOUND` | Tên không nằm trong 32 học sinh (và chưa bật `--fallback`) | Nếu có `possible_typo_suggestions` → hỏi lại người dùng. Nếu chắc chắn học sinh ngoài danh sách → gọi lại kèm `--fallback` để ghi vào `Checking Note Tổng Hợp` |
| `AMBIGUOUS_STUDENT` | Tên ngắn khớp >= 2 học sinh | Hỏi người dùng chọn 1 tên trong `details.candidates` |
| `MISSING_TARGET` | Thiếu `--student` và `--spreadsheet-id` | Hỏi người dùng tên học sinh cần thao tác |
| `MISSING_RANGE` / `INVALID_RANGE` | Thiếu vùng khi `update` hoặc sai cú pháp A1 | Báo lỗi cú pháp và yêu cầu người dùng cung cấp vùng dạng `'TênTab'!A1:D5` |
| `MISSING_VALUES` / `INVALID_VALUES` / `INVALID_VALUES_JSON` | Dữ liệu không phải mảng 2D JSON `[[...]]` | Kiểm tra lại bước parse; nếu thiếu nội dung từ người dùng thì hỏi bổ sung |
| `CREDENTIALS_NOT_FOUND` / `CREDENTIALS_WRONG_TYPE` | Chưa có file `service_account.json` hợp lệ | Nhắc người dùng đặt file JSON key Service Account vào thư mục tool |
| `PERMISSION_DENIED` | Service Account chưa được cấp quyền Editor trên folder Drive | Báo người dùng Share folder Drive cho `details.service_account_email` với quyền **Editor** |
| `GOOGLE_API_BAD_REQUEST` | Tên tab không tồn tại hoặc phạm vi vượt lưới | Chạy `info` để kiểm tra danh sách tab thực tế và báo lại người dùng |

---

## 5. Cài đặt Service Account (làm 1 lần duy nhất)

1. Vào **Google Cloud Console** → bật 2 API: **Google Sheets API** và **Google Drive API**.
2. Vào **IAM & Admin → Service Accounts** → tạo Service Account → tab **Keys** → **Add Key → Create new key → JSON** → tải về và lưu thành `tool_google_sheets_agent/service_account.json` (hoặc export `GOOGLE_APPLICATION_CREDENTIALS=/duong/dan/key.json`).
3. Mở file JSON vừa tải, copy trường `client_email` (dạng `xxx@xxx.iam.gserviceaccount.com`).
4. Vào thư mục Google Drive [`1_l1Q64Mg3t1ytNXiFbm0Xanqw4IvJYsZ`](https://drive.google.com/drive/folders/1_l1Q64Mg3t1ytNXiFbm0Xanqw4IvJYsZ) → bấm **Share** → dán `client_email` → chọn quyền **Editor** → lưu. *(Share ở cấp thư mục sẽ tự áp dụng cho toàn bộ 32 file học sinh và `Checking Note Tổng Hợp` bên trong.)*
5. Cài thư viện Python:
   ```bash
   cd "/Users/minhduc/Công việc trung tâm/tool_google_sheets_agent"
   python3 -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   ```
