# Quy trình điểm danh tự động IELTS Flex (SharePoint Excel -> Office Scripts)

Tài liệu hướng dẫn chuẩn (SOP) để bất kỳ phiên AI nào cũng có thể đọc và thực hiện ngay việc trích xuất danh sách học sinh từ sheet `LỊCH HỌC` sang sheet `ĐIỂM DANH` mà không cần dò lại cấu trúc workbook hay quy tắc màu sắc.

---

## 1. Tổng quan & Thông tin workbook

- **Tên file:** `SECP_THEO DÕI HỌC VIÊN ACA_IELTS FLEX.xlsx`
- **Link SharePoint:** https://scotsenglishaus.sharepoint.com/:x:/r/sites/cntt/_layouts/15/Doc.aspx?sourcedoc=%7B6BEC912F-1D91-4A2F-B902-AC3C2E92D0D5%7D&file=SECP_THEO%20D%C3%95I%20H%E1%BB%8CC%20VI%C3%8AN%20ACA_IELTS%20FLEX.xlsx&action=default&mobileredirect=true&DefaultItemOpen=1&web=1
- **Quy tắc an toàn file dùng chung:**
  - Tuyệt đối không tải file `.xlsx` về máy sửa rồi upload đè (tránh mất dữ liệu người khác đang nhập đồng thời).
  - Luôn xuất mã Office Scripts (TypeScript) để người dùng dán và chạy trực tiếp trên Excel Online (`Tự động hóa` -> `Tập lệnh mới`).

### Cấu trúc 2 sheet chính

**Sheet `LỊCH HỌC`:**
- Các ngày trong tuần (`TUE`, `WED`, ...) được ngăn cách bằng cột dọc tô màu đỏ (ví dụ cột `K` ngăn giữa `TUE` và `WED`).
- Mỗi ngày gồm **4 cột tô màu + 1 cột trắng bên phải** (cột trắng là ghi chú/ngoại lệ, không lấy).
- 3 ca học nằm ở các khối hàng:
  - **Ca 2 (14h30-16h30):** hàng `6-7` (ví dụ `TUE` là `F6:J7`, `WED` là `L6:P7`).
  - **Ca 3 (17h00-19h00):** hàng `9-10` (ví dụ `TUE` là `F9:J10`, `WED` là `L9:P10`).
  - **Ca 4 (19h-21h):** hàng `12-13` (ví dụ `TUE` là `F12:J13`, `WED` là `L12:P13`).
- Hàng `8` và hàng `11` là hàng trắng ngăn cách giữa các ca (bỏ qua).

**Sheet `ĐIỂM DANH`:**
- **Hàng 1:** tiêu đề các cột (ngày dạng `dd/mm/yyyy`).
  - *Lưu ý:* trong bảng có thể có cột tiêu đề trùng hoặc gõ nhầm tháng (ví dụ `CEE1` ở tháng 11 cũng ghi `02/12/2026`). Luôn bám theo tên cột chữ cái chính xác do người dùng chỉ định (ví dụ `CFJ`, kiểm tra `CFJ1`).
- **Hàng 2:** hàng dropdown lọc (Filter) — **không được xóa hoặc ghi đè**.
- **Hàng 3 trở đi:** dữ liệu học sinh.
- **Cột `I`:** Họ tên (một số ô có kèm trình độ/tiền tố như `Nguyễn Khánh Linh 6.0`, `Nguyễn Hương Giang 6.0`, `NP Trần Khánh Huyền`).

---

## 2. Bảng 8 mã màu HEX chuẩn (cố định theo vị trí ô)

> **Cảnh báo cho AI:** Không tự đo hoặc đoán mã hex từ ảnh chụp màn hình vì color profile/nén ảnh làm lệch RGB. Luôn dùng đúng 8 mã hex chuẩn dưới đây theo vị trí tương ứng trong khối 4x2 của từng ca:

| Vị trí trong ca (4 cột x 2 hàng) | Tên màu | Mã HEX chuẩn |
| --- | --- | --- |
| Hàng trên - Cột 1 | Xanh dương | `#8DB3E2` |
| Hàng trên - Cột 2 | Tím | `#B4A7D6` |
| Hàng trên - Cột 3 | Nâu | `#7A3700` |
| Hàng trên - Cột 4 | Vàng | `#FFFF00` |
| Hàng dưới - Cột 1 | Xám | `#BFBFBF` |
| Hàng dưới - Cột 2 | Xanh lá | `#7AD694` |
| Hàng dưới - Cột 3 | Hồng cam | `#F28E86` |
| Hàng dưới - Cột 4 | Hồng | `#F9A8FF` |

---

## 3. Quy tắc lọc & tính điểm danh

### A. Ô & dòng được phép lấy / phải bỏ qua
- Chỉ lấy ô có tô màu trong khối 4 cột x 2 hàng của mỗi ca. Bỏ toàn bộ ô nền trắng, hàng trắng (`8`, `11`), và cột trắng bên phải mỗi ngày.
- **Bỏ qua hoàn toàn (không điểm danh):**
  - Ô lớp chuyên đề (ví dụ `F7 - Lớp chuyên đề Nghe - đọc thầy Tùng`).
  - Ô họp phụ huynh: `HỌP PH ...`.
  - Học viên `trial ...` (ví dụ `trial Nguyễn Kim Khang - IE ST A`).
  - Ghi chú tác vụ không phải buổi học: ví dụ `Việt Trinh gửi tài liệu` (chữ đỏ).
  - Tiêu đề phụ / ghi chú phòng học: `Ngồi ở tầng ...`, `LỚP PHÁT ÂM`, `ngồi ở tầng 2 phòng kính`.

### B. Quy tắc quy đổi số buổi (count) & màu nền
- **Học bình thường -> ghi `1` + tô đúng màu ô:**
  - Bao gồm cả các bạn có ghi chú phụ như: `muộn`, `muộn 10'`, `BÙ 2/12`, `BÙ 1/12`, `chỉ 1/12`, `chỉ học thầy`, `thi nói`, `6/12 thi`, `test`, `phát sách 5.0`.
  - Khi đưa vào script, lược bỏ tiền tố trình độ (`IE 5.0`, `IE ST`, `IE FO`, `ACA 2`, `ACA 3`, `Aca Flex`, `NP mất gốc`, `Mất gốc`, `Ngữ pháp`, `Buổi thứ 2 -`, dấu `'`), tên giáo viên trong ngoặc (`(Quân)`, `(Huyền)`, `(Đức)`, ...), và các ghi chú đuôi ở trên; chỉ giữ lại tên học sinh.
- **Tự học / ngồi làm bài tập -> ghi `0` + vẫn tô đúng màu ô:**
  - Dòng có ghi `tự học` (ví dụ `Đào Ngọc Tú tự học`, `Ngô Bảo Hân (Huyền) tự học`) hoặc `chỉ 2/12 ngồi làm BT`.
- **Lớp phát âm (`LỚP PHÁT ÂM`) -> ghi `0` + tô đúng màu ô (`#F9A8FF`):**
  - Toàn bộ học sinh nằm trong ô `LỚP PHÁT ÂM` (trừ dòng ghi chú tiêu đề hoặc `... gửi tài liệu`) đều ghi `0` và tô màu `#F9A8FF`.

### C. Quy tắc gộp trùng trong cùng ngày

Nếu 1 học sinh xuất hiện ở nhiều ca trong cùng 1 ngày:
- 2 ca học thường (`1 + 1`) -> gộp thành `2`.
- 1 ca học thường (`1`) + 1 ca tự học hoặc lớp phát âm (`0`) -> ghi `1` và giữ màu của ca học chính (`1`).
- 2 ca học thường (`1 + 1`) nhưng **khác màu giáo viên**: ghi `2`, chọn 1 màu để tô và **bắt buộc ghi chú cảnh báo** cho người dùng biết học sinh đó học 2 màu khác nhau.

### D. Quy tắc tách trùng tên, tên rút gọn & sửa lỗi gõ

Trong workbook hiện có các case cần xử lý riêng khi map với cột `I` của `ĐIỂM DANH`:
- **Trùng họ tên giữa 2 học sinh khác nhau:**
  - `Nguyễn Khánh Linh`: tách bằng `requireToken: "6.0"` (bạn học lớp IE 6.0 - màu `#8DB3E2`) và `excludeToken: "6.0"` (bạn còn lại - màu `#7A3700` hoặc `#F9A8FF`).
- **Tên ngắn dễ match nhầm vào tên dài hơn:**
  - `Nguyễn Ngọc Hà` (Lớp phát âm) vs `Nguyễn Ngọc Hà Vy`: dùng `excludeToken: "vy"` cho `Nguyễn Ngọc Hà`.
  - `Trọng Phúc`: dùng `altNames: ["Nguyễn Trọng Phúc"]`.
  - `Tú Uyên`: dùng `altNames: ["Vũ Tú Uyên"]`.
  - `Phương Oanh`: dùng `altNames: ["Nguyễn Phương Oanh"]`.
  - `Thế Anh`: dùng `altNames: ["Hoàng Thế Anh"]`.
  - `Phạm Thanh Hiền`: dùng `altNames: ["Phạm Thị Thanh Hiền"]`.
  - `Phạm Hải Phương` và `Hải Phương`: là cùng 1 học sinh (không tách riêng).
- **Lỗi chính tả thường gặp trên lịch:**
  - `Trần AAnh Tuấn` -> chuẩn hóa thành `Trần Anh Tuấn`.
  - `Nguyễn Thị Tâm Như` / `Nguyễn Huy Anh` / `Trần Khánh Huyền`: có thể có tiền tố `NP` hoặc `Aca Flex` ở cột `I`, được xử lý tự động nhờ bước khớp cụm từ con (`includes(" <ten> ")`).

---

## 4. Cách cấp dữ liệu & giới hạn trình duyệt

### Cách 1: Gửi ảnh chụp (Khuyên dùng - nhanh và chuẩn nhất)

Người dùng gửi:
- 3 ảnh của cùng 1 ngày (Ca 2, Ca 3, Ca 4), mỗi ảnh bao trọn 4 cột màu x 2 hàng của ca đó.
- **Mẹo kiểm tra chống nhầm ngày:** kiểm tra vạch đỏ ngăn cách ngày ở mép trái/phải ảnh. Nếu một ảnh có vạch đỏ ở mép trái còn ảnh kia có vạch đỏ ở mép phải thì đang bị chụp lẫn giữa 2 ngày khác nhau (ví dụ `TUE` và `WED`).
- Mã cột đích trên sheet `ĐIỂM DANH` (ví dụ `CFJ`, tiêu đề ngày `02/12/2026`).
- Nêu rõ ghi mới hay xóa dữ liệu cũ của cột đó rồi ghi lại.

### Cách 2: Đọc qua trình duyệt tích hợp (nếu người dùng yêu cầu tự mở link)
- **Điều kiện quyền:** Trong Antigravity App, phải:
  - Vào `Settings > Browser > Browser Actuation Rules > Execute URLs`: thêm Allow cho `https://excel.officeapps.live.com` và `https://scotsenglishaus.sharepoint.com`, xóa rule `*` nếu có.
  - Chuyển Permission Preset từ `Turbo` sang `Auto` hoặc `Default` (vì `Turbo` cấp wildcard `*`, khiến cross-site iframe `excel.officeapps.live.com` bị hệ thống che đen vùng lưới).
- **Giới hạn kỹ thuật bắt buộc biết:**
  - Không thể click chọn ô, `dblclick`, hoặc nhấn `Enter` trong ô Tên/Formula Bar bên trong iframe cross-origin (`UNSUPPORTED_IN_CROSS_ORIGIN_FRAME`).
  - Không dùng các thao tác click tọa độ thô đó. Chỉ dùng thanh cuộn và zoom (~70%) để chụp 3 ảnh unclipped cho Ca 2, Ca 3, Ca 4 (nhớ cuộn thanh cuộn ngang sang trái để mép trái cột đầu tiên sau cột đóng băng `A:B` không bị che khuất).

---

## 5. Quy trình 4 bước bắt buộc cho AI

Mỗi khi nhận yêu cầu điểm danh, AI thực hiện tuần tự 4 bước sau:

1. **Kiểm tra đầu vào:**
   - Xác nhận đủ 3 ảnh Ca 2, Ca 3, Ca 4 cùng 1 ngày (đối chiếu vị trí vạch đỏ). Nếu phát hiện lệch ngày -> báo ngay cho người dùng trước khi xuất code.
   - Xác nhận mã cột đích (`TARGET_COL`, ví dụ `CFJ`) và chế độ ghi (`CLEAR_BEFORE_WRITE = true/false`).
2. **Trích xuất & áp dụng quy tắc lọc:**
   - Đọc từng ô màu theo đúng 8 mã hex chuẩn ở Mục 2.
   - Áp dụng đúng quy tắc ở Mục 3: bỏ `HỌP PH`, `trial`, lớp chuyên đề, ghi chú phòng/tài liệu; đổi `tự học`/`ngồi làm BT`/`LỚP PHÁT ÂM` -> `0`; đổi học thường -> `1`.
3. **Kiểm tra trùng lặp bằng script phụ (Python):**
   - Chuẩn hóa tên (NFD, bỏ dấu, `đ -> d`, lowercase) để tìm mọi cặp:
     - Trùng chính xác (học 2 ca -> gộp `2`, hoặc 1 ca chính + 1 ca `0` -> giữ `1` theo màu ca chính).
     - Tên ngắn là chuỗi con của tên dài (ví dụ `Nguyễn Ngọc Hà` vs `Nguyễn Ngọc Hà Vy`) để gắn `excludeToken` / `altNames`.
4. **Xuất Office Script hoàn chỉnh + cảnh báo:**
   - Điền mảng `entries` vào template chuẩn ở Mục 6.
   - Liệt kê ngắn gọn các trường hợp đặc biệt đã gộp `2`, đã đặt `0`, hoặc 2 ca khác màu để người dùng kiểm tra nhanh.

---

## 6. Template Office Script chuẩn & lỗi biên dịch cần tránh

### Các lỗi Office Scripts bắt buộc phải tránh
- **`Only arrow functions may be used in array method callbacks`:**
  - Mọi callback trong `.map()`, `.filter()`, `.forEach()` bắt buộc viết dạng arrow function `(x) => norm(x)`. Tuyệt đối không viết `.map(norm)`.
- **Không dùng `.replaceAll()`** (target ES của Office Scripts có thể không hỗ trợ): dùng `.replace(/.../g, "...")`.
- **Xóa cột an toàn:**
  - Chỉ xóa từ hàng 3 trở xuống (`${TARGET_COL}3:${TARGET_COL}${lastRow}`), dùng `clear(ExcelScript.ClearApplyTo.contents)` + `.getFormat().getFill().clear()` để giữ nguyên tiêu đề hàng 1, filter hàng 2, và viền bảng.
- **Không ghi nhầm khi mơ hồ:**
  - Chỉ ghi ô khi `matches.length === 1`. Nếu `0` hoặc `>= 2`, giữ nguyên ô trống và in ra `console.log` (`KHÔNG TÌM THẤY` / `TRÙNG NHIỀU DÒNG`).

### Template TypeScript chuẩn

```ts
function main(workbook: ExcelScript.Workbook) {
  const sheet = workbook.getWorksheet("ĐIỂM DANH");
  if (!sheet) {
    console.log("Không tìm thấy sheet ĐIỂM DANH");
    return;
  }

  const TARGET_COL = "CFJ"; // <-- ĐỔI MÃ CỘT ĐÍCH TẠI ĐÂY
  const CLEAR_BEFORE_WRITE = true; // true = xóa dữ liệu & màu cũ từ hàng 3 trở xuống trước khi ghi

  const headerText = sheet.getRange(`${TARGET_COL}1`).getText();
  console.log(`Cột đích: ${TARGET_COL}1 = "${headerText}"`);

  const used = sheet.getUsedRange();
  if (!used) return;
  const lastRow = used.getRowIndex() + used.getRowCount();

  if (CLEAR_BEFORE_WRITE) {
    const clearRange = sheet.getRange(`${TARGET_COL}3:${TARGET_COL}${lastRow}`);
    clearRange.clear(ExcelScript.ClearApplyTo.contents);
    clearRange.getFormat().getFill().clear();
  }

  const nameTexts = sheet.getRange(`I3:I${lastRow}`).getTexts();

  const norm = (s: string): string =>
    s
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[đĐ]/g, "d")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();

  interface Entry {
    name: string;
    color: string;
    count: number;
    altNames?: string[];
    requireToken?: string;
    excludeToken?: string;
  }

  const entries: Entry[] = [
    // <-- AI ĐIỀN DANH SÁCH HỌC SINH ĐÃ LỌC & GỘP TRÙNG TẠI ĐÂY
    // Ví dụ:
    // { name: "Phạm Thanh Mai", color: "#8DB3E2", count: 1 },
    // { name: "Bùi Khánh Chi", color: "#8DB3E2", count: 2 },
    // { name: "Ngô Bảo Hân", color: "#B4A7D6", count: 0 },
    // { name: "Nguyễn Khánh Linh", color: "#7A3700", count: 1, excludeToken: "6.0" },
    // { name: "Trọng Phúc", color: "#7A3700", count: 1, altNames: ["Nguyễn Trọng Phúc"] },
  ];

  const rows = nameTexts.map((r, idx) => ({
    rowNum: idx + 3,
    raw: (r[0] || "").trim(),
    n: norm(r[0] || ""),
  }));

  let updated = 0;
  const notFound: string[] = [];
  const ambiguous: string[] = [];

  for (const item of entries) {
    const candidates = [item.name, ...(item.altNames || [])].map((x) => norm(x));

    const filterTokens = (r: { n: string }) => {
      if (item.requireToken && !r.n.includes(norm(item.requireToken))) return false;
      if (item.excludeToken && r.n.includes(norm(item.excludeToken))) return false;
      return true;
    };

    // 1) Khớp chính xác
    let matches: { rowNum: number; raw: string; n: string }[] = [];
    for (const targetNorm of candidates) {
      matches = rows.filter((r) => r.n === targetNorm && filterTokens(r));
      if (matches.length > 0) break;
    }

    // 2) Khớp nguyên cụm từ (xử lý tiền tố/hậu tố như "NP ...", "... 6.0")
    if (matches.length === 0) {
      for (const targetNorm of candidates) {
        matches = rows.filter(
          (r) => r.n !== "" && ` ${r.n} `.includes(` ${targetNorm} `) && filterTokens(r)
        );
        if (matches.length > 0) break;
      }
    }

    if (matches.length === 1) {
      const m = matches[0];
      const cell = sheet.getRange(`${TARGET_COL}${m.rowNum}`);
      cell.setValue(item.count);
      cell.getFormat().getFill().setColor(item.color);
      cell.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
      updated++;
    } else if (matches.length === 0) {
      notFound.push(`${item.name} (${item.color}, ${item.count})`);
    } else {
      const list = matches.map((m) => `I${m.rowNum}:"${m.raw}"`).join(", ");
      ambiguous.push(`${item.name} (${item.color}, ${item.count}) -> [${list}]`);
    }
  }

  console.log(`Đã cập nhật: ${updated}/${entries.length} học sinh`);
  if (notFound.length > 0) {
    console.log(`--- KHÔNG TÌM THẤY (${notFound.length}) ---`);
    notFound.forEach((x) => console.log("  " + x));
  }
  if (ambiguous.length > 0) {
    console.log(`--- TRÙNG NHIỀU DÒNG (${ambiguous.length}) ---`);
    ambiguous.forEach((x) => console.log("  " + x));
  }
}
```

---

## 7. Hướng dẫn chạy trên Excel Online & Prompt mẫu cho lần sau

### Cách chạy script (3 bước)
1. Mở file Excel trên SharePoint -> chọn tab **Tự động hóa** -> **Tập lệnh mới** -> **Tạo từ trình chỉnh sửa mã**.
2. Xóa toàn bộ code mặc định, dán đoạn Office Script AI tạo vào -> bấm **Chạy**.
3. Kiểm tra khung **Đầu ra** bên dưới:
   - Xác nhận dòng `Cột đích: <CỘT>1 = "<đúng ngày>"` và `Đã cập nhật: X/X học sinh`.
   - Nếu có mục `KHÔNG TÌM THẤY` hoặc `TRÙNG NHIỀU DÒNG`, copy log gửi lại AI để bổ sung `altNames` hoặc `requireToken`/`excludeToken`.

### Prompt mẫu dùng cho các lần sau

```text
Đọc quy trình tại @QUY_TRINH_DIEM_DANH_AI.md và làm đúng theo hướng dẫn. Điểm danh từ 3 ảnh lịch học đính kèm vào cột <MÃ_CỘT> (<dd/mm/yyyy>) của sheet ĐIỂM DANH (CLEAR_BEFORE_WRITE = true). Xuất luôn đoạn Office Script hoàn chỉnh và liệt kê các bạn học 2 ca / ghi 0 / trùng tên cần lưu ý.
```
