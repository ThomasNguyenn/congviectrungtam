# Công việc trung tâm (`congviectrungtam`)

Bộ công cụ và tài liệu quy trình hỗ trợ vận hành công việc tại trung tâm Scots English.

## Cấu trúc thư mục

- `QUY_TRINH_DIEM_DANH_AI.md` — Quy trình chuẩn (SOP) điểm danh tự động IELTS Flex (SharePoint Excel -> Office Scripts).
- `LogoScotsEnglish (1)-01.png` — Logo gốc dùng cho tool tạo phiếu điểm.
- `tool_google_sheets_agent/` — Công cụ Python (`sheets_tool.py`) đọc/ghi Google Sheets học sinh qua Google Service Account, kèm hướng dẫn vận hành cho AI Agent (`AGENT_INSTRUCTIONS.md`) và unit tests (`test_sheets_tool.py`).
- `tool_phieu_diem_ielts/` — Công cụ Python (`tao_phieu_diem.py`) tạo hàng loạt ảnh Phiếu Thông Báo Kết Quả IELTS từ file Excel, kèm hướng dẫn (`HUONG_DAN_SU_DUNG.md`).

## Ghi chú cài đặt

- Các môi trường ảo `.venv/` và file khóa nhạy cảm (`service_account.json`, `.env`) được loại trừ qua `.gitignore`.
- Xem chi tiết cài đặt và cách chạy trong từng thư mục:
  - `tool_google_sheets_agent/AGENT_INSTRUCTIONS.md`
  - `tool_phieu_diem_ielts/HUONG_DAN_SU_DUNG.md`
