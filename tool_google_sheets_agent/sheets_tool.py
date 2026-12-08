#!/usr/bin/env python3
"""
Google Sheets Student Tool (Service Account) cho AI Agent.

Hỗ trợ:
- Lấy danh sách học sinh & tra cứu tên (có gợi ý lỗi chính tả + định tuyến fallback sang Checking Note Tổng Hợp).
- Lấy metadata spreadsheet (danh sách tab, kích thước lưới).
- Đọc dữ liệu theo vùng A1 hoặc toàn bộ tab (spreadsheets.values.get).
- Append dòng mới (spreadsheets.values.append).
- Ghi đè vùng cụ thể (spreadsheets.values.update).
- Đồng bộ lại danh sách file từ Google Drive folder.

Dùng được cả qua CLI (trả về JSON chuẩn trên stdout) lẫn import trực tiếp trong Python AI Agent.
"""

from __future__ import annotations

import argparse
import difflib
import json
import os
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = BASE_DIR / "students_config.json"
DEFAULT_CREDENTIALS_PATH = BASE_DIR / "service_account.json"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",
]

VALID_VALUE_INPUT_OPTIONS = ("USER_ENTERED", "RAW")
VALID_INSERT_DATA_OPTIONS = ("INSERT_ROWS", "OVERWRITE")
VALID_VALUE_RENDER_OPTIONS = ("FORMATTED_VALUE", "UNFORMATTED_VALUE", "FORMULA")

# Regex cho phần tọa độ A1 sau dấu '!' (vd: A1, A1:D10, A:D, 1:5, A2:Z)
_A1_CELL_PART_RE = re.compile(
    r"^(?:"
    r"[A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?"  # A1 hoặc A1:D10
    r"|[A-Za-z]{1,3}:[A-Za-z]{1,3}"             # A:D
    r"|\d+:\d+"                                 # 1:10
    r"|[A-Za-z]{1,3}\d+:[A-Za-z]{1,3}"          # A2:Z
    r")$"
)

# Regex trích xuất spreadsheet ID nếu người dùng truyền nguyên URL Google Sheets
_SHEET_URL_RE = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")


class ToolError(Exception):
    """Lỗi có cấu trúc để AI Agent đọc code + message và báo lại người dùng."""

    def __init__(self, code: str, message: str, details: dict[str, Any] | None = None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.details = details or {}

    def to_dict(self, action: str | None = None) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "ok": False,
            "error": {
                "code": self.code,
                "message": self.message,
                "details": self.details,
            },
        }
        if action:
            payload["action"] = action
        return payload


def normalize_name(text: str) -> str:
    """Chuẩn hóa tên tiếng Việt: bỏ dấu, đ->d, lowercase, gộp khoảng trắng."""
    if not isinstance(text, str):
        return ""
    decomposed = unicodedata.normalize("NFD", text)
    stripped = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    stripped = stripped.replace("đ", "d").replace("Đ", "d")
    return re.sub(r"\s+", " ", stripped).strip().lower()


def sheet_url(spreadsheet_id: str) -> str:
    return f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"


def extract_spreadsheet_id(raw: str) -> str:
    raw = raw.strip()
    m = _SHEET_URL_RE.search(raw)
    if m:
        return m.group(1)
    return raw


def quote_sheet_name(sheet_name: str) -> str:
    """Bọc tên tab trong dấu nháy đơn nếu có khoảng trắng hoặc ký tự đặc biệt/Unicode."""
    name = sheet_name.strip()
    if name.startswith("'") and name.endswith("'") and len(name) >= 2:
        return name
    if re.fullmatch(r"[A-Za-z0-9_]+", name):
        return name
    escaped = name.replace("'", "''")
    return f"'{escaped}'"


def normalize_a1_range(a1_range: str, allow_sheet_only: bool = False) -> str:
    """
    Kiểm tra và chuẩn hóa chuỗi A1 notation.
    Ví dụ hợp lệ:
      - "Trang tính1!A1:D10" -> "'Trang tính1'!A1:D10"
      - "'Trang tính1'!A1"   -> "'Trang tính1'!A1"
      - "A1:C5"              -> "A1:C5"
      - "118!A1"             -> "'118'!A1" (an toàn với tên tab toàn số)
      - "Trang tính1"        -> "'Trang tính1'" (chỉ khi allow_sheet_only=True)
    """
    if not isinstance(a1_range, str) or not a1_range.strip():
        raise ToolError(
            "INVALID_RANGE",
            "Tham số range không được để trống.",
            {"expected_examples": ["'Trang tính1'!A1:J10", "'Trang tính1'!A1", "A1:D5"]},
        )

    raw = a1_range.strip()
    if "!" in raw:
        sheet_part, cell_part = raw.rsplit("!", 1)
        sheet_part = sheet_part.strip()
        cell_part = cell_part.strip()
        if not sheet_part:
            raise ToolError(
                "INVALID_RANGE",
                f"Tên tab trong range không hợp lệ: {a1_range!r}",
            )
        if not _A1_CELL_PART_RE.match(cell_part):
            raise ToolError(
                "INVALID_RANGE",
                f"Tọa độ ô A1 không hợp lệ: {cell_part!r} trong {a1_range!r}",
                {"expected_examples": ["'Trang tính1'!A1:J10", "'118'!A1", "A2:E2"]},
            )
        # Tên tab toàn số như "118" hoặc "48" trong Checking Note cũng nên bọc nháy đơn
        if re.fullmatch(r"\d+", sheet_part):
            quoted = f"'{sheet_part}'"
        else:
            quoted = quote_sheet_name(sheet_part)
        return f"{quoted}!{cell_part.upper()}"

    # Không có dấu '!'
    if _A1_CELL_PART_RE.match(raw):
        return raw.upper()

    if allow_sheet_only:
        if re.fullmatch(r"\d+", raw):
            return f"'{raw}'"
        return quote_sheet_name(raw)

    raise ToolError(
        "INVALID_RANGE",
        f"Định dạng range A1 không hợp lệ: {a1_range!r}. Cần dạng 'TênTab'!A1:D5 hoặc A1:D5.",
        {"received": a1_range},
    )


def validate_values_2d(values: Any) -> list[list[Any]]:
    """
    Kiểm tra dữ liệu ghi phải là mảng 2 chiều JSON: [[col1, col2, ...], ...].
    Tự parse nếu truyền vào dạng JSON string.
    """
    if isinstance(values, str):
        try:
            values = json.loads(values)
        except json.JSONDecodeError as exc:
            raise ToolError(
                "INVALID_VALUES_JSON",
                f"Tham số values không phải JSON hợp lệ: {exc.msg}",
                {"position": exc.pos, "expected": '[["giá trị 1", "giá trị 2"]]'},
            ) from exc

    if not isinstance(values, list) or len(values) == 0:
        raise ToolError(
            "INVALID_VALUES",
            "Tham số values phải là mảng 2 chiều không rỗng dạng [[...], ...].",
            {"received_type": type(values).__name__},
        )

    cleaned: list[list[Any]] = []
    for row_idx, row in enumerate(values):
        if not isinstance(row, list):
            raise ToolError(
                "INVALID_VALUES",
                f"Phần tử thứ {row_idx} của values phải là list (1 dòng dữ liệu), không phải {type(row).__name__}.",
                {"row_index": row_idx, "expected": '[["a", "b"], ["c", "d"]]'},
            )
        cleaned_row: list[Any] = []
        for col_idx, cell in enumerate(row):
            if cell is None:
                cleaned_row.append("")
            elif isinstance(cell, (str, int, float, bool)):
                cleaned_row.append(cell)
            else:
                raise ToolError(
                    "INVALID_CELL_TYPE",
                    f"Ô tại dòng {row_idx}, cột {col_idx} có kiểu không hợp lệ ({type(cell).__name__}). Chỉ hỗ trợ string/number/bool/null.",
                    {"row_index": row_idx, "col_index": col_idx},
                )
        cleaned.append(cleaned_row)
    return cleaned


def load_config(config_path: str | Path | None = None) -> dict[str, Any]:
    path = Path(config_path) if config_path else DEFAULT_CONFIG_PATH
    if not path.exists():
        raise ToolError(
            "CONFIG_NOT_FOUND",
            f"Không tìm thấy file cấu hình danh sách học sinh: {path}",
            {"config_path": str(path)},
        )
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ToolError(
            "CONFIG_INVALID_JSON",
            f"File cấu hình bị lỗi JSON: {exc}",
            {"config_path": str(path)},
        ) from exc


def resolve_credentials_path(credentials_path: str | Path | None = None) -> Path:
    candidates: list[tuple[str, Path]] = []
    if credentials_path:
        candidates.append(("parameter --credentials", Path(credentials_path)))
    env_path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS")
    if env_path:
        candidates.append(("env GOOGLE_APPLICATION_CREDENTIALS", Path(env_path)))
    candidates.append(("default path", DEFAULT_CREDENTIALS_PATH))

    for _, p in candidates:
        expanded = p.expanduser()
        if expanded.is_file():
            return expanded

    raise ToolError(
        "CREDENTIALS_NOT_FOUND",
        "Không tìm thấy file JSON key của Google Service Account.",
        {
            "checked": [f"{src}: {str(p)}" for src, p in candidates],
            "how_to_fix": (
                "Tải JSON key từ Google Cloud Console (IAM & Admin -> Service Accounts -> Keys -> Add Key -> JSON), "
                f"lưu thành '{DEFAULT_CREDENTIALS_PATH}' hoặc đặt biến môi trường GOOGLE_APPLICATION_CREDENTIALS "
                "hoặc truyền cờ --credentials <path>."
            ),
        },
    )


def resolve_student(
    student: str | None = None,
    spreadsheet_id: str | None = None,
    use_fallback: bool = False,
    config_path: str | Path | None = None,
) -> dict[str, Any]:
    """
    Tra cứu target spreadsheet từ tên học sinh hoặc spreadsheet_id trực tiếp.
    Trả về dict mô tả trạng thái khớp:
      - match_type: "direct_id" | "exact" | "partial_unique" | "special" | "fallback"
    Ném ToolError:
      - MISSING_TARGET: không truyền cả student lẫn spreadsheet_id
      - AMBIGUOUS_STUDENT: tên khớp >= 2 học sinh
      - STUDENT_NOT_FOUND: không khớp học sinh nào (khi use_fallback=False), kèm suggestions & fallback info
    """
    cfg = load_config(config_path)
    fallback = cfg["fallback_spreadsheet"]
    extras = cfg.get("extra_spreadsheets", [])
    students = cfg.get("students", [])

    if spreadsheet_id:
        sid = extract_spreadsheet_id(spreadsheet_id)
        if not sid:
            raise ToolError("INVALID_SPREADSHEET_ID", "spreadsheet_id không hợp lệ.")
        matched_name = sid
        for s in students:
            if s["spreadsheet_id"] == sid:
                matched_name = s["name"]
                break
        else:
            if fallback["spreadsheet_id"] == sid:
                matched_name = fallback["name"]
            else:
                for ex in extras:
                    if ex["spreadsheet_id"] == sid:
                        matched_name = ex["name"]
                        break
        return {
            "name": matched_name,
            "spreadsheet_id": sid,
            "url": sheet_url(sid),
            "match_type": "direct_id",
            "in_student_list": any(s["spreadsheet_id"] == sid for s in students),
            "routed_to_fallback": sid == fallback["spreadsheet_id"],
            "requested_student": student,
        }

    if not student or not student.strip():
        raise ToolError(
            "MISSING_TARGET",
            "Cần cung cấp tên học sinh (--student) hoặc ID file (--spreadsheet-id).",
        )

    query_raw = student.strip()
    query_norm = normalize_name(query_raw)

    # 1. Kiểm tra nếu người dùng chỉ định trực tiếp Checking Note Tổng Hợp hoặc file đặc biệt
    if query_norm in (normalize_name(fallback["name"]), "checking_note_tong_hop", "fallback"):
        return {
            "name": fallback["name"],
            "spreadsheet_id": fallback["spreadsheet_id"],
            "url": sheet_url(fallback["spreadsheet_id"]),
            "match_type": "special",
            "in_student_list": False,
            "routed_to_fallback": True,
            "requested_student": query_raw,
        }

    for ex in extras:
        if query_norm == normalize_name(ex["name"]):
            return {
                "name": ex["name"],
                "spreadsheet_id": ex["spreadsheet_id"],
                "url": sheet_url(ex["spreadsheet_id"]),
                "match_type": "special",
                "in_student_list": False,
                "routed_to_fallback": False,
                "requested_student": query_raw,
            }

    # 2. Khớp chính xác (đã chuẩn hóa dấu tiếng Việt)
    indexed = [(s, normalize_name(s["name"])) for s in students]
    exact = [s for s, norm in indexed if norm == query_norm]
    if len(exact) == 1:
        s = exact[0]
        return {
            "name": s["name"],
            "spreadsheet_id": s["spreadsheet_id"],
            "url": sheet_url(s["spreadsheet_id"]),
            "match_type": "exact",
            "in_student_list": True,
            "routed_to_fallback": False,
            "requested_student": query_raw,
        }

    # 3. Khớp cụm từ con (vd: "Diệu Huyền" -> "Trần Diệu Huyền") nếu DUY NHẤT
    token_matches = [
        s
        for s, norm in indexed
        if f" {query_norm} " in f" {norm} "
    ]
    if len(token_matches) == 1:
        s = token_matches[0]
        return {
            "name": s["name"],
            "spreadsheet_id": s["spreadsheet_id"],
            "url": sheet_url(s["spreadsheet_id"]),
            "match_type": "partial_unique",
            "in_student_list": True,
            "routed_to_fallback": False,
            "requested_student": query_raw,
        }
    if len(token_matches) > 1:
        raise ToolError(
            "AMBIGUOUS_STUDENT",
            f"Tên '{query_raw}' khớp với {len(token_matches)} học sinh. Hãy yêu cầu người dùng làm rõ họ tên đầy đủ.",
            {
                "requested_student": query_raw,
                "candidates": [
                    {"name": c["name"], "spreadsheet_id": c["spreadsheet_id"]}
                    for c in token_matches
                ],
            },
        )

    # 4. Không có trong danh sách -> kiểm tra gợi ý gõ nhầm
    norm_to_student = {norm: s for s, norm in indexed}
    close_norms = difflib.get_close_matches(query_norm, list(norm_to_student.keys()), n=3, cutoff=0.72)
    suggestions = [norm_to_student[n]["name"] for n in close_norms]

    if use_fallback:
        return {
            "name": fallback["name"],
            "spreadsheet_id": fallback["spreadsheet_id"],
            "url": sheet_url(fallback["spreadsheet_id"]),
            "match_type": "fallback",
            "in_student_list": False,
            "routed_to_fallback": True,
            "requested_student": query_raw,
            "possible_typo_suggestions": suggestions,
        }

    raise ToolError(
        "STUDENT_NOT_FOUND",
        f"Không tìm thấy học sinh '{query_raw}' trong danh sách 32 học sinh.",
        {
            "requested_student": query_raw,
            "possible_typo_suggestions": suggestions,
            "fallback_spreadsheet": {
                "name": fallback["name"],
                "spreadsheet_id": fallback["spreadsheet_id"],
                "url": sheet_url(fallback["spreadsheet_id"]),
            },
            "hint": (
                "Nếu nghi gõ sai chính tả, hãy hỏi lại người dùng dựa trên possible_typo_suggestions. "
                "Nếu chắc chắn học sinh nằm ngoài danh sách, gọi lại với cờ --fallback (use_fallback=True) "
                "để ghi vào file Checking Note Tổng Hợp."
            ),
        },
    )


class GoogleSheetsAgentTool:
    """Client Google Sheets & Drive API sử dụng Service Account."""

    def __init__(
        self,
        credentials_path: str | Path | None = None,
        config_path: str | Path | None = None,
        sheets_service: Any | None = None,
        drive_service: Any | None = None,
    ):
        self.credentials_path = credentials_path
        self.config_path = Path(config_path) if config_path else DEFAULT_CONFIG_PATH
        self._sheets_service = sheets_service
        self._drive_service = drive_service
        self._service_account_email: str | None = None

    def _load_credentials(self) -> Any:
        cred_file = resolve_credentials_path(self.credentials_path)
        try:
            raw_json = json.loads(cred_file.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise ToolError(
                "CREDENTIALS_INVALID_JSON",
                f"File credentials không phải JSON hợp lệ: {cred_file}",
                {"error": str(exc)},
            ) from exc

        if raw_json.get("type") != "service_account":
            raise ToolError(
                "CREDENTIALS_WRONG_TYPE",
                f"File {cred_file} không phải Service Account key (type={raw_json.get('type')!r}).",
                {"expected_type": "service_account"},
            )

        self._service_account_email = raw_json.get("client_email")

        try:
            from google.oauth2 import service_account
        except ImportError as exc:
            raise ToolError(
                "MISSING_DEPENDENCY",
                "Thiếu thư viện google-auth / google-api-python-client.",
                {"install_command": f"pip install -r {BASE_DIR / 'requirements.txt'}"},
            ) from exc

        return service_account.Credentials.from_service_account_file(str(cred_file), scopes=SCOPES)

    @property
    def sheets(self) -> Any:
        if self._sheets_service is None:
            creds = self._load_credentials()
            try:
                from googleapiclient.discovery import build
            except ImportError as exc:
                raise ToolError(
                    "MISSING_DEPENDENCY",
                    "Thiếu thư viện google-api-python-client.",
                    {"install_command": f"pip install -r {BASE_DIR / 'requirements.txt'}"},
                ) from exc
            self._sheets_service = build("sheets", "v4", credentials=creds, cache_discovery=False)
        return self._sheets_service

    @property
    def drive(self) -> Any:
        if self._drive_service is None:
            creds = self._load_credentials()
            try:
                from googleapiclient.discovery import build
            except ImportError as exc:
                raise ToolError(
                    "MISSING_DEPENDENCY",
                    "Thiếu thư viện google-api-python-client.",
                    {"install_command": f"pip install -r {BASE_DIR / 'requirements.txt'}"},
                ) from exc
            self._drive_service = build("drive", "v3", credentials=creds, cache_discovery=False)
        return self._drive_service

    def _wrap_api_error(self, exc: Exception, spreadsheet_id: str | None = None) -> ToolError:
        status = getattr(getattr(exc, "resp", None), "status", None)
        reason = str(exc)
        if status == 403:
            sa_hint = (
                f"Hãy Share thư mục Drive cho email Service Account ({self._service_account_email}) với quyền Editor."
                if self._service_account_email
                else "Hãy Share thư mục Drive cho client_email trong file service_account.json với quyền Editor."
            )
            return ToolError(
                "PERMISSION_DENIED",
                f"Service Account không có quyền truy cập/chỉnh sửa file (HTTP 403). {sa_hint}",
                {
                    "http_status": 403,
                    "spreadsheet_id": spreadsheet_id,
                    "service_account_email": self._service_account_email,
                    "raw_error": reason,
                },
            )
        if status == 404:
            return ToolError(
                "SPREADSHEET_NOT_FOUND",
                f"Không tìm thấy spreadsheet trên Google Drive (HTTP 404): {spreadsheet_id}",
                {"http_status": 404, "spreadsheet_id": spreadsheet_id, "raw_error": reason},
            )
        if status == 400:
            return ToolError(
                "GOOGLE_API_BAD_REQUEST",
                f"Google Sheets API từ chối yêu cầu (HTTP 400). Kiểm tra lại tên tab hoặc vùng A1.",
                {"http_status": 400, "spreadsheet_id": spreadsheet_id, "raw_error": reason},
            )
        return ToolError(
            "GOOGLE_API_ERROR",
            f"Lỗi khi gọi Google API: {reason}",
            {"http_status": status, "spreadsheet_id": spreadsheet_id},
        )

    def _get_first_sheet_title(self, spreadsheet_id: str) -> str:
        try:
            meta = (
                self.sheets.spreadsheets()
                .get(spreadsheetId=spreadsheet_id, fields="sheets.properties.title")
                .execute()
            )
        except Exception as exc:
            raise self._wrap_api_error(exc, spreadsheet_id) from exc

        sheets_list = meta.get("sheets", [])
        if not sheets_list:
            raise ToolError(
                "NO_SHEETS_FOUND",
                f"Spreadsheet {spreadsheet_id} không có tab (sheet) nào.",
            )
        return sheets_list[0]["properties"]["title"]

    # ------------------------------------------------------------------
    # Public Tool Actions
    # ------------------------------------------------------------------

    def list_students(self, live: bool = False) -> dict[str, Any]:
        cfg = load_config(self.config_path)
        if not live:
            return {
                "ok": True,
                "action": "list",
                "source": "local_config",
                "folder_id": cfg["folder_id"],
                "student_count": len(cfg.get("students", [])),
                "fallback_spreadsheet": cfg["fallback_spreadsheet"],
                "extra_spreadsheets": cfg.get("extra_spreadsheets", []),
                "students": cfg.get("students", []),
            }

        folder_id = cfg["folder_id"]
        files: list[dict[str, Any]] = []
        page_token: str | None = None
        try:
            while True:
                resp = (
                    self.drive.files()
                    .list(
                        q=(
                            f"'{folder_id}' in parents "
                            "and mimeType = 'application/vnd.google-apps.spreadsheet' "
                            "and trashed = false"
                        ),
                        fields="nextPageToken, files(id, name, modifiedTime)",
                        orderBy="name",
                        pageSize=100,
                        pageToken=page_token,
                        supportsAllDrives=True,
                        includeItemsFromAllDrives=True,
                    )
                    .execute()
                )
                files.extend(resp.get("files", []))
                page_token = resp.get("nextPageToken")
                if not page_token:
                    break
        except Exception as exc:
            raise self._wrap_api_error(exc, folder_id) from exc

        return {
            "ok": True,
            "action": "list",
            "source": "google_drive_live",
            "folder_id": folder_id,
            "total_spreadsheets": len(files),
            "files": [
                {
                    "name": f["name"],
                    "spreadsheet_id": f["id"],
                    "modified_time": f.get("modifiedTime"),
                    "url": sheet_url(f["id"]),
                }
                for f in files
            ],
        }

    def sync_folder(self) -> dict[str, Any]:
        """Quét lại Drive folder và cập nhật students_config.json (giữ nguyên fallback & extra)."""
        cfg = load_config(self.config_path)
        live_res = self.list_students(live=True)
        fallback_id = cfg["fallback_spreadsheet"]["spreadsheet_id"]
        extra_ids = {ex["spreadsheet_id"] for ex in cfg.get("extra_spreadsheets", [])}

        existing_order = {s["spreadsheet_id"]: s.get("index", 9999) for s in cfg.get("students", [])}
        synced_students: list[dict[str, Any]] = []
        for f in live_res["files"]:
            sid = f["spreadsheet_id"]
            if sid == fallback_id or sid in extra_ids:
                continue
            synced_students.append({"name": f["name"], "spreadsheet_id": sid})

        synced_students.sort(key=lambda item: (existing_order.get(item["spreadsheet_id"], 9999), item["name"]))
        for idx, item in enumerate(synced_students, start=1):
            item["index"] = idx

        cfg["students"] = synced_students
        self.config_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        return {
            "ok": True,
            "action": "sync",
            "config_path": str(self.config_path),
            "student_count": len(synced_students),
            "students": synced_students,
        }

    def get_spreadsheet_info(
        self,
        student: str | None = None,
        spreadsheet_id: str | None = None,
        use_fallback: bool = False,
    ) -> dict[str, Any]:
        target = resolve_student(
            student=student,
            spreadsheet_id=spreadsheet_id,
            use_fallback=use_fallback,
            config_path=self.config_path,
        )
        sid = target["spreadsheet_id"]
        try:
            meta = (
                self.sheets.spreadsheets()
                .get(
                    spreadsheetId=sid,
                    fields="spreadsheetId,properties(title,locale,timeZone),sheets.properties(sheetId,title,index,gridProperties(rowCount,columnCount))",
                )
                .execute()
            )
        except Exception as exc:
            raise self._wrap_api_error(exc, sid) from exc

        sheets_info = []
        for sh in meta.get("sheets", []):
            props = sh.get("properties", {})
            grid = props.get("gridProperties", {})
            sheets_info.append(
                {
                    "sheet_id": props.get("sheetId"),
                    "title": props.get("title"),
                    "index": props.get("index"),
                    "row_count": grid.get("rowCount"),
                    "column_count": grid.get("columnCount"),
                }
            )

        return {
            "ok": True,
            "action": "info",
            "target": target,
            "data": {
                "spreadsheet_id": meta.get("spreadsheetId", sid),
                "title": meta.get("properties", {}).get("title"),
                "locale": meta.get("properties", {}).get("locale"),
                "time_zone": meta.get("properties", {}).get("timeZone"),
                "url": sheet_url(sid),
                "sheets": sheets_info,
            },
        }

    def read_values(
        self,
        student: str | None = None,
        spreadsheet_id: str | None = None,
        a1_range: str | None = None,
        all_sheets: bool = False,
        value_render_option: str = "FORMATTED_VALUE",
        use_fallback: bool = False,
    ) -> dict[str, Any]:
        if value_render_option not in VALID_VALUE_RENDER_OPTIONS:
            raise ToolError(
                "INVALID_RENDER_OPTION",
                f"value_render_option không hợp lệ: {value_render_option!r}",
                {"allowed": list(VALID_VALUE_RENDER_OPTIONS)},
            )

        target = resolve_student(
            student=student,
            spreadsheet_id=spreadsheet_id,
            use_fallback=use_fallback,
            config_path=self.config_path,
        )
        sid = target["spreadsheet_id"]

        if all_sheets:
            info = self.get_spreadsheet_info(spreadsheet_id=sid)["data"]
            sheet_titles = [s["title"] for s in info["sheets"]]
            ranges = [
                f"'{t}'" if re.fullmatch(r"\d+", t) else quote_sheet_name(t)
                for t in sheet_titles
            ]
            try:
                resp = (
                    self.sheets.spreadsheets()
                    .values()
                    .batchGet(
                        spreadsheetId=sid,
                        ranges=ranges,
                        valueRenderOption=value_render_option,
                    )
                    .execute()
                )
            except Exception as exc:
                raise self._wrap_api_error(exc, sid) from exc

            sheets_data = []
            for title, vr in zip(sheet_titles, resp.get("valueRanges", [])):
                rows = vr.get("values", [])
                sheets_data.append(
                    {
                        "sheet": title,
                        "range": vr.get("range"),
                        "row_count": len(rows),
                        "values": rows,
                    }
                )
            return {
                "ok": True,
                "action": "read",
                "target": target,
                "data": {
                    "mode": "all_sheets",
                    "sheet_count": len(sheets_data),
                    "sheets": sheets_data,
                },
            }

        if a1_range:
            normalized_range = normalize_a1_range(a1_range, allow_sheet_only=True)
        else:
            first_title = self._get_first_sheet_title(sid)
            normalized_range = f"'{first_title}'" if re.fullmatch(r"\d+", first_title) else quote_sheet_name(first_title)

        try:
            resp = (
                self.sheets.spreadsheets()
                .values()
                .get(
                    spreadsheetId=sid,
                    range=normalized_range,
                    valueRenderOption=value_render_option,
                )
                .execute()
            )
        except Exception as exc:
            raise self._wrap_api_error(exc, sid) from exc

        rows = resp.get("values", [])
        return {
            "ok": True,
            "action": "read",
            "target": target,
            "data": {
                "range": resp.get("range", normalized_range),
                "row_count": len(rows),
                "values": rows,
            },
        }

    def append_values(
        self,
        values: list[list[Any]] | str,
        student: str | None = None,
        spreadsheet_id: str | None = None,
        a1_range: str | None = None,
        value_input_option: str = "USER_ENTERED",
        insert_data_option: str = "INSERT_ROWS",
        use_fallback: bool = False,
        dry_run: bool = False,
    ) -> dict[str, Any]:
        """Thêm dòng mới bằng Google Sheets API spreadsheets.values.append."""
        if value_input_option not in VALID_VALUE_INPUT_OPTIONS:
            raise ToolError(
                "INVALID_VALUE_INPUT_OPTION",
                f"value_input_option không hợp lệ: {value_input_option!r}",
                {"allowed": list(VALID_VALUE_INPUT_OPTIONS)},
            )
        if insert_data_option not in VALID_INSERT_DATA_OPTIONS:
            raise ToolError(
                "INVALID_INSERT_DATA_OPTION",
                f"insert_data_option không hợp lệ: {insert_data_option!r}",
                {"allowed": list(VALID_INSERT_DATA_OPTIONS)},
            )

        cleaned_values = validate_values_2d(values)
        target = resolve_student(
            student=student,
            spreadsheet_id=spreadsheet_id,
            use_fallback=use_fallback,
            config_path=self.config_path,
        )
        sid = target["spreadsheet_id"]

        if a1_range:
            normalized_range = normalize_a1_range(a1_range, allow_sheet_only=True)
            if "!" not in normalized_range and not _A1_CELL_PART_RE.match(normalized_range):
                normalized_range = f"{normalized_range}!A1"
        elif dry_run:
            normalized_range = "<auto:first_sheet>!A1"
        else:
            first_title = self._get_first_sheet_title(sid)
            quoted = f"'{first_title}'" if re.fullmatch(r"\d+", first_title) else quote_sheet_name(first_title)
            normalized_range = f"{quoted}!A1"

        if dry_run:
            return {
                "ok": True,
                "action": "append",
                "dry_run": True,
                "target": target,
                "request": {
                    "range": normalized_range,
                    "value_input_option": value_input_option,
                    "insert_data_option": insert_data_option,
                    "row_count": len(cleaned_values),
                    "values": cleaned_values,
                },
            }

        try:
            resp = (
                self.sheets.spreadsheets()
                .values()
                .append(
                    spreadsheetId=sid,
                    range=normalized_range,
                    valueInputOption=value_input_option,
                    insertDataOption=insert_data_option,
                    includeValuesInResponse=True,
                    body={"values": cleaned_values},
                )
                .execute()
            )
        except Exception as exc:
            raise self._wrap_api_error(exc, sid) from exc

        updates = resp.get("updates", {})
        return {
            "ok": True,
            "action": "append",
            "dry_run": False,
            "target": target,
            "data": {
                "table_range": resp.get("tableRange"),
                "updated_range": updates.get("updatedRange"),
                "updated_rows": updates.get("updatedRows", 0),
                "updated_columns": updates.get("updatedColumns", 0),
                "updated_cells": updates.get("updatedCells", 0),
                "written_values": updates.get("updatedData", {}).get("values", cleaned_values),
            },
        }

    def update_values(
        self,
        a1_range: str,
        values: list[list[Any]] | str,
        student: str | None = None,
        spreadsheet_id: str | None = None,
        value_input_option: str = "USER_ENTERED",
        use_fallback: bool = False,
        dry_run: bool = False,
    ) -> dict[str, Any]:
        """Ghi đè vùng cụ thể bằng Google Sheets API spreadsheets.values.update."""
        if not a1_range or not a1_range.strip():
            raise ToolError(
                "MISSING_RANGE",
                "Lệnh update (ghi đè) bắt buộc phải có tham số --range cụ thể (vd: 'Trang tính1'!A2:J2).",
            )
        if value_input_option not in VALID_VALUE_INPUT_OPTIONS:
            raise ToolError(
                "INVALID_VALUE_INPUT_OPTION",
                f"value_input_option không hợp lệ: {value_input_option!r}",
                {"allowed": list(VALID_VALUE_INPUT_OPTIONS)},
            )

        normalized_range = normalize_a1_range(a1_range, allow_sheet_only=False)
        cleaned_values = validate_values_2d(values)
        target = resolve_student(
            student=student,
            spreadsheet_id=spreadsheet_id,
            use_fallback=use_fallback,
            config_path=self.config_path,
        )
        sid = target["spreadsheet_id"]

        if dry_run:
            return {
                "ok": True,
                "action": "update",
                "dry_run": True,
                "target": target,
                "request": {
                    "range": normalized_range,
                    "value_input_option": value_input_option,
                    "row_count": len(cleaned_values),
                    "values": cleaned_values,
                },
            }

        try:
            resp = (
                self.sheets.spreadsheets()
                .values()
                .update(
                    spreadsheetId=sid,
                    range=normalized_range,
                    valueInputOption=value_input_option,
                    includeValuesInResponse=True,
                    body={"values": cleaned_values},
                )
                .execute()
            )
        except Exception as exc:
            raise self._wrap_api_error(exc, sid) from exc

        return {
            "ok": True,
            "action": "update",
            "dry_run": False,
            "target": target,
            "data": {
                "updated_range": resp.get("updatedRange"),
                "updated_rows": resp.get("updatedRows", 0),
                "updated_columns": resp.get("updatedColumns", 0),
                "updated_cells": resp.get("updatedCells", 0),
                "written_values": resp.get("updatedData", {}).get("values", cleaned_values),
            },
        }


# ----------------------------------------------------------------------
# JSON Schema definitions cho AI Agent Frameworks (OpenAI / Gemini / Anthropic)
# ----------------------------------------------------------------------

TOOL_DEFINITIONS: list[dict[str, Any]] = [
    {
        "name": "sheets_resolve_student",
        "description": (
            "Tra cứu tên học sinh trong danh sách 32 học sinh để lấy spreadsheet_id. "
            "Báo rõ nếu tên mơ hồ (nhiều học sinh trùng), gợi ý lỗi chính tả, hoặc định tuyến sang 'Checking Note Tổng Hợp' nếu học sinh không có trong danh sách."
        ),
        "parameters": {
            "type": "object",
            "properties": {
                "student": {"type": "string", "description": "Họ tên học sinh cần tra cứu (hoặc 'Checking Note Tổng Hợp')."},
                "use_fallback": {
                    "type": "boolean",
                    "default": False,
                    "description": "True để tự động định tuyến sang file Checking Note Tổng Hợp nếu học sinh không nằm trong danh sách 32 bạn.",
                },
            },
            "required": ["student"],
        },
    },
    {
        "name": "sheets_get_info",
        "description": "Lấy thông tin metadata của file Google Sheet (tiêu đề, URL, danh sách tên các tab/sheet và số dòng/cột).",
        "parameters": {
            "type": "object",
            "properties": {
                "student": {"type": "string", "description": "Tên học sinh hoặc 'Checking Note Tổng Hợp'."},
                "spreadsheet_id": {"type": "string", "description": "ID hoặc URL Google Sheet (dùng thay thế student)."},
                "use_fallback": {"type": "boolean", "default": False},
            },
        },
    },
    {
        "name": "sheets_read_values",
        "description": "Đọc dữ liệu từ một vùng A1 cụ thể hoặc toàn bộ các tab của file Google Sheet học sinh.",
        "parameters": {
            "type": "object",
            "properties": {
                "student": {"type": "string", "description": "Tên học sinh hoặc 'Checking Note Tổng Hợp'."},
                "spreadsheet_id": {"type": "string", "description": "ID hoặc URL Google Sheet."},
                "a1_range": {
                    "type": "string",
                    "description": "Vùng A1 cần đọc (vd: \"'Trang tính1'!A1:J50\"). Bỏ trống để đọc toàn bộ tab đầu tiên.",
                },
                "all_sheets": {"type": "boolean", "default": False, "description": "True để đọc tất cả các tab."},
                "value_render_option": {
                    "type": "string",
                    "enum": ["FORMATTED_VALUE", "UNFORMATTED_VALUE", "FORMULA"],
                    "default": "FORMATTED_VALUE",
                },
                "use_fallback": {"type": "boolean", "default": False},
            },
        },
    },
    {
        "name": "sheets_append_values",
        "description": "Thêm một hoặc nhiều dòng mới vào cuối bảng bằng Google Sheets API values.append.",
        "parameters": {
            "type": "object",
            "properties": {
                "student": {"type": "string", "description": "Tên học sinh hoặc 'Checking Note Tổng Hợp'."},
                "spreadsheet_id": {"type": "string", "description": "ID hoặc URL Google Sheet."},
                "values": {
                    "type": "array",
                    "items": {"type": "array", "items": {}},
                    "description": "Mảng 2 chiều các dòng cần thêm, vd: [[\"06/12/2026\", \"Đức\", \"Reading\", \"Unit 5\"]].",
                },
                "a1_range": {
                    "type": "string",
                    "description": "Vùng bảng đích để append (vd: \"'Trang tính1'!A1\" hoặc \"'118'!A1\"). Bỏ trống để tự chọn tab đầu tiên.",
                },
                "value_input_option": {
                    "type": "string",
                    "enum": ["USER_ENTERED", "RAW"],
                    "default": "USER_ENTERED",
                },
                "insert_data_option": {
                    "type": "string",
                    "enum": ["INSERT_ROWS", "OVERWRITE"],
                    "default": "INSERT_ROWS",
                },
                "use_fallback": {
                    "type": "boolean",
                    "default": False,
                    "description": "True nếu học sinh không có trong danh sách 32 bạn và cần ghi vào Checking Note Tổng Hợp.",
                },
                "dry_run": {"type": "boolean", "default": False, "description": "True để kiểm tra hợp lệ mà không ghi thật."},
            },
            "required": ["values"],
        },
    },
    {
        "name": "sheets_update_values",
        "description": "Ghi đè dữ liệu vào một vùng A1 cụ thể bằng Google Sheets API values.update.",
        "parameters": {
            "type": "object",
            "properties": {
                "student": {"type": "string", "description": "Tên học sinh hoặc 'Checking Note Tổng Hợp'."},
                "spreadsheet_id": {"type": "string", "description": "ID hoặc URL Google Sheet."},
                "a1_range": {
                    "type": "string",
                    "description": "BẮT BUỘC. Vùng A1 chính xác cần ghi đè (vd: \"'Trang tính1'!A2:D2\").",
                },
                "values": {
                    "type": "array",
                    "items": {"type": "array", "items": {}},
                    "description": "Mảng 2 chiều dữ liệu ghi đè khớp kích thước vùng.",
                },
                "value_input_option": {
                    "type": "string",
                    "enum": ["USER_ENTERED", "RAW"],
                    "default": "USER_ENTERED",
                },
                "use_fallback": {"type": "boolean", "default": False},
                "dry_run": {"type": "boolean", "default": False},
            },
            "required": ["a1_range", "values"],
        },
    },
]


def _load_values_arg(values_str: str | None, values_file: str | None) -> Any:
    if values_file:
        p = Path(values_file)
        if not p.is_file():
            raise ToolError("VALUES_FILE_NOT_FOUND", f"Không tìm thấy file JSON values: {p}")
        return p.read_text(encoding="utf-8")
    if values_str is not None:
        return values_str
    raise ToolError("MISSING_VALUES", "Thiếu tham số dữ liệu: cần truyền --values hoặc --values-file.")


def _add_common_flags(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--credentials", help="Đường dẫn file JSON key của Service Account.")
    parser.add_argument("--config", help="Đường dẫn file students_config.json tùy chỉnh.")


def _add_target_flags(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--student", help="Họ tên học sinh (hoặc 'Checking Note Tổng Hợp').")
    parser.add_argument("--spreadsheet-id", help="Spreadsheet ID hoặc link Google Sheets trực tiếp.")
    parser.add_argument(
        "--fallback",
        action="store_true",
        help="Tự động chuyển sang file Checking Note Tổng Hợp nếu học sinh không có trong danh sách 32 bạn.",
    )


def build_cli_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheets_tool.py",
        description="Google Sheets Tool (Service Account) cho AI Agent - hỗ trợ info, read, append, update.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_list = sub.add_parser("list", help="Liệt kê danh sách 32 học sinh và file Checking Note Tổng Hợp.")
    _add_common_flags(p_list)
    p_list.add_argument("--live", action="store_true", help="Truy vấn trực tiếp thư mục Google Drive qua Drive API.")

    p_sync = sub.add_parser("sync", help="Quét thư mục Google Drive và cập nhật lại students_config.json.")
    _add_common_flags(p_sync)

    p_resolve = sub.add_parser("resolve", help="Kiểm tra tên học sinh khớp file nào (không gọi Sheets API).")
    _add_common_flags(p_resolve)
    _add_target_flags(p_resolve)

    p_info = sub.add_parser("info", help="Lấy metadata và danh sách tab của spreadsheet.")
    _add_common_flags(p_info)
    _add_target_flags(p_info)

    p_read = sub.add_parser("read", help="Đọc dữ liệu từ spreadsheet (values.get / batchGet).")
    _add_common_flags(p_read)
    _add_target_flags(p_read)
    p_read.add_argument("--range", dest="a1_range", help="Vùng A1 cần đọc (vd: \"'Trang tính1'!A1:J50\").")
    p_read.add_argument("--all-sheets", action="store_true", help="Đọc dữ liệu tất cả các tab.")
    p_read.add_argument(
        "--render-option",
        default="FORMATTED_VALUE",
        choices=VALID_VALUE_RENDER_OPTIONS,
        help="Cách hiển thị giá trị ô (mặc định FORMATTED_VALUE).",
    )

    p_append = sub.add_parser("append", help="Thêm dòng mới vào cuối bảng (values.append).")
    _add_common_flags(p_append)
    _add_target_flags(p_append)
    p_append.add_argument("--range", dest="a1_range", help="Vùng bảng đích (vd: \"'Trang tính1'!A1\"). Bỏ trống = tab đầu.")
    p_append.add_argument("--values", help='JSON 2D array các dòng cần thêm, vd: \'[["a","b"]]\'.')
    p_append.add_argument("--values-file", help="Đường dẫn file JSON chứa mảng 2D values.")
    p_append.add_argument(
        "--value-input-option",
        default="USER_ENTERED",
        choices=VALID_VALUE_INPUT_OPTIONS,
        help="USER_ENTERED (mặc định, hiểu công thức/ngày) hoặc RAW.",
    )
    p_append.add_argument(
        "--insert-data-option",
        default="INSERT_ROWS",
        choices=VALID_INSERT_DATA_OPTIONS,
        help="INSERT_ROWS (mặc định, chèn dòng mới) hoặc OVERWRITE.",
    )
    p_append.add_argument("--dry-run", action="store_true", help="Chỉ kiểm tra hợp lệ & target, không ghi lên Sheet.")

    p_update = sub.add_parser("update", help="Ghi đè vùng cụ thể (values.update).")
    _add_common_flags(p_update)
    _add_target_flags(p_update)
    p_update.add_argument("--range", dest="a1_range", required=True, help="BẮT BUỘC. Vùng A1 cần ghi đè (vd: \"'Trang tính1'!A2:D2\").")
    p_update.add_argument("--values", help='JSON 2D array dữ liệu ghi đè, vd: \'[["a","b"]]\'.')
    p_update.add_argument("--values-file", help="Đường dẫn file JSON chứa mảng 2D values.")
    p_update.add_argument(
        "--value-input-option",
        default="USER_ENTERED",
        choices=VALID_VALUE_INPUT_OPTIONS,
        help="USER_ENTERED (mặc định) hoặc RAW.",
    )
    p_update.add_argument("--dry-run", action="store_true", help="Chỉ kiểm tra hợp lệ & target, không ghi lên Sheet.")

    sub.add_parser("schema", help="In JSON Schema định nghĩa các function cho AI Agent framework.")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_cli_parser()
    args = parser.parse_args(argv)
    cmd = args.command

    try:
        if cmd == "schema":
            result = {"ok": True, "action": "schema", "tools": TOOL_DEFINITIONS}
        elif cmd == "resolve":
            target = resolve_student(
                student=args.student,
                spreadsheet_id=args.spreadsheet_id,
                use_fallback=args.fallback,
                config_path=args.config,
            )
            result = {"ok": True, "action": "resolve", "target": target}
        else:
            tool = GoogleSheetsAgentTool(
                credentials_path=getattr(args, "credentials", None),
                config_path=getattr(args, "config", None),
            )
            if cmd == "list":
                result = tool.list_students(live=args.live)
            elif cmd == "sync":
                result = tool.sync_folder()
            elif cmd == "info":
                result = tool.get_spreadsheet_info(
                    student=args.student,
                    spreadsheet_id=args.spreadsheet_id,
                    use_fallback=args.fallback,
                )
            elif cmd == "read":
                result = tool.read_values(
                    student=args.student,
                    spreadsheet_id=args.spreadsheet_id,
                    a1_range=args.a1_range,
                    all_sheets=args.all_sheets,
                    value_render_option=args.render_option,
                    use_fallback=args.fallback,
                )
            elif cmd == "append":
                raw_vals = _load_values_arg(args.values, args.values_file)
                result = tool.append_values(
                    values=raw_vals,
                    student=args.student,
                    spreadsheet_id=args.spreadsheet_id,
                    a1_range=args.a1_range,
                    value_input_option=args.value_input_option,
                    insert_data_option=args.insert_data_option,
                    use_fallback=args.fallback,
                    dry_run=args.dry_run,
                )
            elif cmd == "update":
                raw_vals = _load_values_arg(args.values, args.values_file)
                result = tool.update_values(
                    a1_range=args.a1_range,
                    values=raw_vals,
                    student=args.student,
                    spreadsheet_id=args.spreadsheet_id,
                    value_input_option=args.value_input_option,
                    use_fallback=args.fallback,
                    dry_run=args.dry_run,
                )
            else:
                raise ToolError("UNKNOWN_COMMAND", f"Lệnh không hỗ trợ: {cmd}")

        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except ToolError as err:
        print(json.dumps(err.to_dict(action=cmd), ensure_ascii=False, indent=2))
        return 1
    except Exception as exc:
        err = ToolError("UNEXPECTED_ERROR", str(exc))
        print(json.dumps(err.to_dict(action=cmd), ensure_ascii=False, indent=2))
        return 1


if __name__ == "__main__":
    sys.exit(main())
