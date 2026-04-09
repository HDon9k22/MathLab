from __future__ import annotations

import io
import re
import unicodedata
import zipfile
import shutil
import base64
import binascii
import json
import os
import subprocess
import tempfile
import hashlib
import html as html_lib
import logging
from datetime import datetime
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Tuple

try:
    from docx import Document
except ImportError:
    Document = None

from flask import Flask, jsonify, request, send_file

app = Flask(__name__)

# Configure logging
logging.basicConfig(
    level=logging.DEBUG,
    format='[%(asctime)s] %(levelname)s - %(name)s: %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger(__name__)
logger.info("=" * 60)
logger.info("🚀 MathLab Backend Server - Khởi động")
logger.info("=" * 60)

_METAFILE_PNG_CACHE: Dict[str, str] = {}

HS_ACCOUNTS_FILE = Path(__file__).with_name("accounts_HS.xlsx")
HS_ACCOUNTS_LEGACY_FILE = Path(__file__).with_name("accounts_HS.xlsx.xlsx")
GV_ACCOUNTS_FILE = Path(__file__).with_name("accounts_GV.xlsx")
GV_ACCOUNTS_LEGACY_FILE = Path(__file__).with_name("accounts_GV.xlsx.xlsx")
EXAM_ACCESS_CONFIG_FILE = Path(__file__).with_name("exam_access_config.json")
EXAM_SCOREBOARD_FILE = Path(__file__).with_name("exam_scoreboard.json")

@app.after_request
def add_cors_headers(response):
    # Dev-only CORS: allow frontend opened from Live Server/file origin.
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Methods"] = "GET,POST,OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    return response


def _ns(tag: str) -> str:
    return f"{{http://schemas.openxmlformats.org/spreadsheetml/2006/main}}{tag}"


def _rel_ns(tag: str) -> str:
    return f"{{http://schemas.openxmlformats.org/package/2006/relationships}}{tag}"


def _office_rel_ns(tag: str) -> str:
    return f"{{http://schemas.openxmlformats.org/officeDocument/2006/relationships}}{tag}"


def _normalize(text: str) -> str:
    if text is None:
        return ""
    s = unicodedata.normalize("NFD", str(text))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.lower().strip()
    s = re.sub(r"\s+", " ", s)
    return s


def _safe_float(value) -> float:
    if value is None:
        return 0.0
    s = str(value).strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _safe_int(value) -> int:
    return int(round(_safe_float(value)))


def _col_to_index(cell_ref: str) -> int:
    letters = ""
    for ch in cell_ref:
        if ch.isalpha():
            letters += ch
        else:
            break
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(idx - 1, 0)


def _shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall(_ns("si")):
        chunks = []
        for t in si.iter(_ns("t")):
            chunks.append(t.text or "")
        out.append("".join(chunks))
    return out


def _sheet_paths(zf: zipfile.ZipFile) -> Dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

    rid_to_target = {}
    for rel in rels.findall(_rel_ns("Relationship")):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if rid:
            rid_to_target[rid] = target

    out = {}
    sheets = wb.find(_ns("sheets"))
    if sheets is None:
        return out

    for sheet in sheets.findall(_ns("sheet")):
        name = sheet.attrib.get("name", "")
        rid = sheet.attrib.get(_office_rel_ns("id"))
        target = rid_to_target.get(rid, "")
        if not target:
            continue
        if target.startswith("/"):
            path = target.lstrip("/")
        elif target.startswith("xl/"):
            path = target
        else:
            path = f"xl/{target}"
        out[name] = path
    return out


def _cell_value(cell: ET.Element, shared: List[str]):
    ctype = cell.attrib.get("t")
    if ctype == "inlineStr":
        text_node = cell.find(f"{_ns('is')}/{_ns('t')}")
        return (text_node.text or "") if text_node is not None else ""
    v = cell.find(_ns("v"))
    if v is None:
        return ""
    raw = v.text or ""
    if ctype == "s":
        idx = int(raw) if raw.isdigit() else -1
        if 0 <= idx < len(shared):
            return shared[idx]
        return ""
    return raw


def _read_sheet_rows(zf: zipfile.ZipFile, path: str, shared: List[str]) -> List[List[str]]:
    if path not in zf.namelist():
        return []
    root = ET.fromstring(zf.read(path))
    data = root.find(_ns("sheetData"))
    if data is None:
        return []

    rows = []
    for row in data.findall(_ns("row")):
        cells = {}
        max_col = -1
        for cell in row.findall(_ns("c")):
            ref = cell.attrib.get("r", "A1")
            col = _col_to_index(ref)
            max_col = max(max_col, col)
            cells[col] = _cell_value(cell, shared)
        if max_col < 0:
            rows.append([])
            continue
        full_row = [""] * (max_col + 1)
        for idx, val in cells.items():
            full_row[idx] = (val or "").strip()
        rows.append(full_row)
    return rows


def _find_col(headers: List[str], aliases: List[str]) -> int:
    normalized = [_normalize(h) for h in headers]
    for alias in aliases:
        alias_n = _normalize(alias)
        for i, h in enumerate(normalized):
            if h == alias_n:
                return i
    return -1


def _pick_sheet(sheet_names: List[str], targets: List[str]) -> str | None:
    if not sheet_names:
        return None
    normalized_map = {_normalize(name): name for name in sheet_names}
    for t in targets:
        found = normalized_map.get(_normalize(t))
        if found:
            return found
    for name in sheet_names:
        n = _normalize(name)
        for t in targets:
            if _normalize(t) in n:
                return name
    return None


def _get_student_account(username: str) -> dict | None:
    user_key = str(username or "").strip().lower()
    if not user_key:
        return None

    path = _hs_accounts_path()
    if not path.exists():
        return None

    try:
        accounts = _parse_hs_accounts_xlsx(path.read_bytes())
    except Exception:
        return None

    for account in accounts:
        if str(account.get("username", "")).strip().lower() == user_key:
            return account
    return None


def _build_summary_from_raw(raw_data: List[dict]) -> List[dict]:
    grouped = defaultdict(list)
    for row in raw_data:
        grouped[row["id"]].append(row)

    out = []
    for sid, rows in grouped.items():
        rows_sorted = sorted(rows, key=lambda x: x["interaction"])
        out.append(
            {
                "id": sid,
                "name": rows_sorted[0]["name"],
                "avgMinutes": 0,
                "prompts": len(rows_sorted),
                "score": 0,
            }
        )
    return sorted(out, key=lambda x: x["id"])


def _hs_accounts_path() -> Path:
    if HS_ACCOUNTS_FILE.exists():
        return HS_ACCOUNTS_FILE
    if HS_ACCOUNTS_LEGACY_FILE.exists():
        return HS_ACCOUNTS_LEGACY_FILE
    return HS_ACCOUNTS_FILE


def _gv_accounts_path() -> Path:
    if GV_ACCOUNTS_FILE.exists():
        return GV_ACCOUNTS_FILE
    if GV_ACCOUNTS_LEGACY_FILE.exists():
        return GV_ACCOUNTS_LEGACY_FILE
    return GV_ACCOUNTS_FILE


def _teacher_usernames() -> set[str]:
    usernames = {"admin"}
    path = _gv_accounts_path()
    if not path.exists():
        return usernames

    try:
        accounts = _parse_gv_accounts_xlsx(path.read_bytes())
    except Exception:
        return usernames

    for account in accounts:
        username = str(account.get("username", "")).strip().lower()
        if username:
            usernames.add(username)
    return usernames


def _is_teacher_username(username: str) -> bool:
    user = str(username or "").strip().lower()
    if not user:
        return False
    return user in _teacher_usernames()


def _teacher_account_map() -> Dict[str, dict]:
    path = _gv_accounts_path()
    if not path.exists():
        return {}

    try:
        accounts = _parse_gv_accounts_xlsx(path.read_bytes())
    except Exception:
        return {}

    out: Dict[str, dict] = {}
    for account in accounts:
        username = str(account.get("username", "")).strip().lower()
        if not username:
            continue
        out[username] = account
    return out


def _default_exam_access() -> Dict[str, bool]:
    return {
        "1": True,
        "2": True,
        "3": True,
        "backup8": False,
        "4": True,
        "5": True,
        "6": True,
        "backup10": False,
    }


def _load_exam_access_config() -> dict:
    default_access = _default_exam_access()
    fallback = {"access": default_access, "updatedAt": "", "updatedBy": ""}
    if not EXAM_ACCESS_CONFIG_FILE.exists():
        return fallback

    try:
        raw = json.loads(EXAM_ACCESS_CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return fallback

    raw_access = raw.get("access", {})
    merged_access = {
        key: bool(raw_access.get(key, default_value))
        for key, default_value in default_access.items()
    }
    return {
        "access": merged_access,
        "updatedAt": str(raw.get("updatedAt", "") or ""),
        "updatedBy": str(raw.get("updatedBy", "") or ""),
    }


def _save_exam_access_config(access: Dict[str, bool], updated_by: str = "") -> None:
    data = {
        "access": {k: bool(v) for k, v in access.items()},
        "updatedAt": datetime.utcnow().replace(microsecond=0).isoformat() + "Z",
        "updatedBy": (updated_by or "").strip(),
    }
    EXAM_ACCESS_CONFIG_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _default_scoreboard_data() -> dict:
    return {"scores": {}, "notifications": {}}


def _score_entry_key(username: str, exam_id: str) -> str:
    user = str(username or "").strip().lower()
    exam = str(exam_id or "").strip()
    return f"{user}::{exam}"


def _load_scoreboard_data() -> dict:
    fallback = _default_scoreboard_data()
    if not EXAM_SCOREBOARD_FILE.exists():
        return fallback

    try:
        raw = json.loads(EXAM_SCOREBOARD_FILE.read_text(encoding="utf-8"))
    except Exception:
        return fallback

    scores = raw.get("scores", {})
    notifications = raw.get("notifications", {})
    if not isinstance(scores, dict):
        scores = {}
    if not isinstance(notifications, dict):
        notifications = {}

    normalized_notifications = {}
    for username, items in notifications.items():
        if not isinstance(items, list):
            continue
        normalized_notifications[str(username).strip().lower()] = [
            item for item in items if isinstance(item, dict)
        ]

    return {"scores": scores, "notifications": normalized_notifications}


def _save_scoreboard_data(data: dict) -> None:
    payload = {
        "scores": data.get("scores", {}) if isinstance(data.get("scores", {}), dict) else {},
        "notifications": data.get("notifications", {})
        if isinstance(data.get("notifications", {}), dict)
        else {},
    }
    EXAM_SCOREBOARD_FILE.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _student_account_map() -> Dict[str, dict]:
    path = _hs_accounts_path()
    if not path.exists():
        return {}
    try:
        accounts = _parse_hs_accounts_xlsx(path.read_bytes())
    except Exception:
        return {}

    out: Dict[str, dict] = {}
    for account in accounts:
        username = str(account.get("username", "")).strip()
        if not username:
            continue
        out[username.lower()] = account
    return out


def _scan_submission_rows() -> List[dict]:
    root = Path(__file__).parent / "submissions" / "_by_school"
    if not root.exists():
        return []

    account_map = _student_account_map()
    rows: List[dict] = []

    for school_dir in root.iterdir():
        if not school_dir.is_dir():
            continue
        for class_dir in school_dir.iterdir():
            if not class_dir.is_dir():
                continue
            for user_dir in class_dir.iterdir():
                if not user_dir.is_dir():
                    continue
                username = user_dir.name
                account = account_map.get(username.lower(), {})
                full_name = str(account.get("fullName", "") or "").strip() or username
                school_name = str(account.get("schoolName", "") or "").strip() or school_dir.name
                homeroom_class = str(account.get("homeroomClass", "") or "").strip() or class_dir.name
                exam_grade = str(account.get("examGrade", "") or "").strip()

                for exam_dir in user_dir.iterdir():
                    if not exam_dir.is_dir() or not exam_dir.name.startswith("exam_"):
                        continue

                    exam_id = exam_dir.name.replace("exam_", "", 1).strip() or "home"
                    all_files = [p for p in exam_dir.rglob("*") if p.is_file()]
                    if not all_files:
                        continue

                    latest_ts = max((p.stat().st_mtime for p in all_files), default=exam_dir.stat().st_mtime)
                    submitted_at = datetime.fromtimestamp(latest_ts).isoformat(timespec="seconds")

                    rows.append(
                        {
                            "username": username,
                            "fullName": full_name,
                            "schoolName": school_name,
                            "homeroomClass": homeroom_class,
                            "examGrade": exam_grade,
                            "examId": exam_id,
                            "submittedAt": submitted_at,
                            "fileCount": len(all_files),
                            "_submittedTs": latest_ts,
                        }
                    )

    rows.sort(key=lambda item: float(item.get("_submittedTs", 0.0)), reverse=True)
    for item in rows:
        item.pop("_submittedTs", None)
    return rows


def _submission_exam_folder_name(exam_id: str) -> str:
    safe_exam = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(exam_id or "home")).strip("._") or "home"
    return f"exam_{safe_exam}"


def _find_submission_exam_dir(username: str, exam_id: str) -> Path | None:
    safe_user = str(username or "").strip()
    if not safe_user:
        return None

    exam_folder_name = _submission_exam_folder_name(exam_id)

    # Ưu tiên đường dẫn chuẩn theo tài khoản hiện tại.
    try:
        preferred = _submission_exam_dir(safe_user, exam_id)
        if preferred.exists() and preferred.is_dir():
            return preferred
    except Exception:
        pass

    # Fallback: dò trong toàn bộ cấu trúc _by_school (trường hợp hồ sơ học sinh đã đổi trường/lớp).
    safe_user_dir = _safe_folder_name(safe_user, "unknown")
    root = Path(__file__).parent / "submissions" / "_by_school"
    if not root.exists():
        return None

    candidates: List[Path] = []
    for user_dir in root.rglob(safe_user_dir):
        if not user_dir.is_dir():
            continue
        exam_dir = user_dir / exam_folder_name
        if exam_dir.exists() and exam_dir.is_dir():
            candidates.append(exam_dir)

    if not candidates:
        return None
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]


def _exam_sort_key(exam_id: str) -> Tuple[int, object]:
    exam_text = str(exam_id or "").strip()
    if exam_text.isdigit():
        return (0, int(exam_text))
    return (1, exam_text)


def _build_accounts_workbook(accounts: List[dict], sheet_name: str) -> bytes:
    headers = ["Ho ten", "Ten dang nhap", "Mat khau", "Ten truong", "Lop sinh hoat", "Lop kiem tra", "Ngay tao"]
    rows = [headers]
    for account in accounts:
        rows.append(
            [
                str(account.get("fullName", "") or "").strip(),
                str(account.get("username", "") or "").strip(),
                str(account.get("password", "") or "").strip(),
                str(account.get("schoolName", "") or "").strip(),
                str(account.get("homeroomClass", "") or "").strip(),
                str(account.get("examGrade", "") or "").strip(),
                str(account.get("createdAt", "") or "").strip(),
            ]
        )

    xml_escape_map = {
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&apos;",
    }

    def xml_escape(value: str) -> str:
        return "".join(xml_escape_map.get(ch, ch) for ch in value)

    workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="{sheet_name}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
""".format(sheet_name=xml_escape(sheet_name))

    workbook_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""

    content_types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"""

    root_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf xfId="0"/></cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
"""

    now = datetime.utcnow().replace(microsecond=0).isoformat() + "Z"
    core_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/"
 xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:dcmitype="http://purl.org/dc/dcmitype/"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>
""".format(now=now)

    app_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex</Application>
</Properties>
"""

    def cell_ref(col_idx: int, row_idx: int) -> str:
        col_idx += 1
        letters = ""
        while col_idx:
            col_idx, rem = divmod(col_idx - 1, 26)
            letters = chr(65 + rem) + letters
        return f"{letters}{row_idx}"

    sheet_rows = []
    for row_idx, row in enumerate(rows, start=1):
        cell_xml = []
        for col_idx, value in enumerate(row):
            ref = cell_ref(col_idx, row_idx)
            cell_xml.append(
                f'<c r="{ref}" t="inlineStr"><is><t>{xml_escape(value)}</t></is></c>'
            )
        sheet_rows.append(f'<row r="{row_idx}">{"".join(cell_xml)}</row>')

    sheet_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>{rows}</sheetData>
</worksheet>
""".format(rows="".join(sheet_rows))

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("docProps/app.xml", app_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buffer.getvalue()


def _write_accounts_file(raw: bytes, write_targets: List[Path]) -> Tuple[bool, str]:
    last_error = None
    for path in write_targets:
        try:
            path.write_bytes(raw)
            return True, path.name
        except PermissionError as exc:
            last_error = exc
            continue

    if last_error:
        return False, "Khong the ghi file Excel. Hay dong file dang mo roi thu lai."
    return False, "Khong the ghi file Excel."


def _parse_hs_accounts_xlsx(data: bytes) -> List[dict]:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        shared = _shared_strings(zf)
        sheet_map = _sheet_paths(zf)
        if not sheet_map:
            return []

        first_sheet_name = list(sheet_map.keys())[0]
        rows = _read_sheet_rows(zf, sheet_map[first_sheet_name], shared)
        if not rows:
            return []

        headers = rows[0]
        idx_name = _find_col(headers, ["Họ tên", "Ho ten", "Full name", "FullName", "Name"])
        idx_username = _find_col(
            headers,
            ["Tên đăng nhập", "Ten dang nhap", "Username", "Tài khoản", "Tai khoan"],
        )
        idx_password = _find_col(headers, ["Mật khẩu", "Mat khau", "Password"])
        idx_school = _find_col(headers, ["Ten truong", "Tên trường", "Truong", "School"])
        idx_homeroom = _find_col(headers, ["Lop sinh hoat", "Lớp sinh hoạt", "Lop", "Homeroom class"])
        idx_exam_grade = _find_col(headers, ["Lop kiem tra", "Lớp kiểm tra", "Exam grade"])
        idx_created = _find_col(headers, ["Ngay tao", "Ngày tạo", "Created at", "CreatedAt", "Created"])

        start_row = 1 if any(i >= 0 for i in [idx_name, idx_username, idx_password]) else 0
        out = []
        for row_idx, row in enumerate(rows[start_row:], start=1):
            def val(i: int) -> str:
                return row[i].strip() if i >= 0 and i < len(row) else ""

            username = val(idx_username) if idx_username >= 0 else (row[0].strip() if len(row) > 0 else "")
            password = val(idx_password) if idx_password >= 0 else (row[1].strip() if len(row) > 1 else "")
            full_name = val(idx_name) if idx_name >= 0 else (row[2].strip() if len(row) > 2 else "")

            if not username or not password:
                continue
            out.append(
                {
                    "fullName": full_name or "Hoc sinh",
                    "username": username,
                    "password": password,
                    "schoolName": val(idx_school),
                    "homeroomClass": val(idx_homeroom),
                    "examGrade": val(idx_exam_grade),
                    "createdAt": val(idx_created),
                    "sourceOrder": row_idx,
                }
            )
        return out


def _parse_gv_accounts_xlsx(data: bytes) -> List[dict]:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        shared = _shared_strings(zf)
        sheet_map = _sheet_paths(zf)
        if not sheet_map:
            return []

        first_sheet_name = list(sheet_map.keys())[0]
        rows = _read_sheet_rows(zf, sheet_map[first_sheet_name], shared)
        if not rows:
            return []

        headers = rows[0]
        idx_name = _find_col(headers, ["Họ tên", "Ho ten", "Full name", "FullName", "Name"])
        idx_username = _find_col(
            headers,
            ["Tên đăng nhập", "Ten dang nhap", "Username", "Tài khoản", "Tai khoan"],
        )
        idx_password = _find_col(headers, ["Mật khẩu", "Mat khau", "Password"])

        start_row = 1 if any(i >= 0 for i in [idx_name, idx_username, idx_password]) else 0
        out = []
        for row in rows[start_row:]:
            def val(i: int) -> str:
                return row[i].strip() if i >= 0 and i < len(row) else ""

            username = val(idx_username) if idx_username >= 0 else (row[0].strip() if len(row) > 0 else "")
            password = val(idx_password) if idx_password >= 0 else (row[1].strip() if len(row) > 1 else "")
            full_name = val(idx_name) if idx_name >= 0 else (row[2].strip() if len(row) > 2 else "")

            if not username or not password:
                continue
            out.append(
                {
                    "fullName": full_name or "Giao vien",
                    "username": username,
                    "password": password,
                }
            )
        return out


def _get_google_api_key() -> str:
    key = os.getenv("GOOGLE_API_KEY", "").strip()
    if key:
        return key

    env_path = Path(__file__).with_name(".env")
    if not env_path.exists():
        return ""

    try:
        for line in env_path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            if k.strip() == "GOOGLE_API_KEY":
                return v.strip().strip('"').strip("'")
    except Exception:
        return ""
    return ""


def _build_gemini_contents(message: str, history: List[dict] | None = None) -> List[dict]:
    contents: List[dict] = []
    if history:
        for turn in history:
            if not isinstance(turn, dict):
                continue
            role = str(turn.get("role", "")).strip().lower()
            text = str(turn.get("text", "")).strip()
            if not text:
                continue
            if role == "bot":
                contents.append({"role": "model", "parts": [{"text": text}]})
            elif role == "user":
                contents.append({"role": "user", "parts": [{"text": text}]})
    contents.append({"role": "user", "parts": [{"text": message}]})
    return contents


def _call_gemini(message: str, history: List[dict] | None = None) -> str:
    api_key = _get_google_api_key()
    if not api_key:
        raise ValueError("Chua cau hinh GOOGLE_API_KEY trong .env")

    model_candidates = [
        os.getenv("GEMINI_MODEL", "gemini-2.5-flash"),
        "gemini-2.0-flash",
        "gemini-flash-latest",
    ]
    models = []
    for model in model_candidates:
        m = (model or "").strip()
        if m and m not in models:
            models.append(m)
    payload = {
        "contents": _build_gemini_contents(message, history),
        "generationConfig": {"temperature": 0.7, "maxOutputTokens": 800},
    }
    payload_bytes = json.dumps(payload).encode("utf-8")

    last_error = "Khong the ket noi Gemini."
    for model in models:
        url = (
            f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
            f"?key={api_key}"
        )
        req = urllib.request.Request(
            url,
            data=payload_bytes,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                raw = resp.read().decode("utf-8")
                data = json.loads(raw)
                candidates = data.get("candidates", [])
                if not candidates:
                    continue
                parts = candidates[0].get("content", {}).get("parts", [])
                text = "".join(p.get("text", "") for p in parts if isinstance(p, dict)).strip()
                if text:
                    return text
        except urllib.error.HTTPError as exc:
            try:
                detail = exc.read().decode("utf-8")
                parsed = json.loads(detail)
                last_error = parsed.get("error", {}).get("message", detail) or str(exc)
            except Exception:
                last_error = str(exc)
            continue
        except Exception as exc:
            last_error = str(exc)
            continue
    raise ValueError(last_error)


def _read_docx_text(file_path: str) -> str:
    """Đọc nội dung từ file .docx, hỗ trợ cả python-docx và zipfile fallback"""
    logger.debug(f"   [_read_docx_text] Đang mở file: {file_path}")
    
    # Thử dùng python-docx nếu có
    if Document is not None:
        try:
            logger.debug(f"   [_read_docx_text] Cố gắng sử dụng python-docx...")
            doc = Document(file_path)
            full_text = []
            for para in doc.paragraphs:
                full_text.append(para.text)
            result = '\n'.join(full_text)
            logger.debug(f"   [_read_docx_text] ✓ Đọc thành công bằng python-docx ({len(result)} chars)")
            return result
        except Exception as e:
            logger.debug(f"   [_read_docx_text] ✗ python-docx thất bại: {e}, chuyển sang zipfile fallback")
            pass
    
    # Fallback: sử dụng zipfile để đọc content từ .docx file
    try:
        logger.debug(f"   [_read_docx_text] Sử dụng zipfile fallback...")
        import xml.etree.ElementTree as ET
        with zipfile.ZipFile(file_path, 'r') as zip_ref:
            xml_content = zip_ref.read('word/document.xml')
            root = ET.fromstring(xml_content)
            # Namespace cho Word documents
            ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            texts = []
            for para in root.findall('.//w:p', ns):
                for text_elem in para.findall('.//w:t', ns):
                    if text_elem.text:
                        texts.append(text_elem.text)
                texts.append('\n')
            result = ''.join(texts)
            logger.debug(f"   [_read_docx_text] ✓ Đọc thành công bằng zipfile ({len(result)} chars)")
            return result
    except Exception as e:
        logger.error(f"   [_read_docx_text] ❌ Lỗi zipfile fallback: {e}")
        return f"Lỗi đọc file: {str(e)}"


def _omml_local_name(node: ET.Element) -> str:
    return node.tag.split("}")[-1] if isinstance(node.tag, str) else ""


def _omml_attr_val(node: ET.Element | None, default: str = "") -> str:
    if node is None:
        return default
    for key, value in node.attrib.items():
        if str(key).split("}")[-1] == "val":
            return str(value)
    return default


def _omml_child(node: ET.Element, name: str) -> ET.Element | None:
    for child in list(node):
        if _omml_local_name(child) == name:
            return child
    return None


def _omml_children(node: ET.Element, name: str) -> list[ET.Element]:
    out: list[ET.Element] = []
    for child in list(node):
        if _omml_local_name(child) == name:
            out.append(child)
    return out


def _omml_wrap(expr: str) -> str:
    s = (expr or "").strip()
    if not s:
        return ""
    return f"{{{s}}}"


def _omml_child_expr(node: ET.Element, name: str) -> str:
    child = _omml_child(node, name)
    if child is None:
        return ""
    return _omml_expr_to_tex(child)


def _omml_delim_char_to_tex(ch: str) -> str:
    mapping = {
        "(": "(",
        ")": ")",
        "[": "[",
        "]": "]",
        "{": "\\{",
        "}": "\\}",
        "|": "|",
        "‖": "\\|",
        "〈": "\\langle",
        "〉": "\\rangle",
        "⟨": "\\langle",
        "⟩": "\\rangle",
        ".": ".",
    }
    return mapping.get(ch, ch or ".")


def _omml_expr_to_tex(node: ET.Element) -> str:
    tag = _omml_local_name(node)

    if tag == "t":
        return node.text or ""

    if tag == "r":
        chunks = [_omml_expr_to_tex(child) for child in list(node)]
        return "".join(chunk for chunk in chunks if chunk)

    if tag == "f":
        num = _omml_child_expr(node, "num")
        den = _omml_child_expr(node, "den")
        num = (num or "").strip()
        den = (den or "").strip()
        if num and den:
            return f"\\frac{{{num}}}{{{den}}}"
        return num or den

    if tag == "rad":
        body = (_omml_child_expr(node, "e") or "").strip()
        degree = (_omml_child_expr(node, "deg") or "").strip()
        if not body:
            return ""
        if degree:
            return f"\\sqrt[{degree}]{{{body}}}"
        return f"\\sqrt{{{body}}}"

    if tag in {"sSub", "sSup", "sSubSup"}:
        base = (_omml_child_expr(node, "e") or "").strip()
        sub = (_omml_child_expr(node, "sub") or "").strip()
        sup = (_omml_child_expr(node, "sup") or "").strip()
        if not base:
            return sub or sup
        base_tex = _omml_wrap(base)
        if tag == "sSub":
            return f"{base_tex}_{{{sub}}}" if sub else base
        if tag == "sSup":
            return f"{base_tex}^{{{sup}}}" if sup else base
        if sub and sup:
            return f"{base_tex}_{{{sub}}}^{{{sup}}}"
        if sub:
            return f"{base_tex}_{{{sub}}}"
        if sup:
            return f"{base_tex}^{{{sup}}}"
        return base

    if tag == "acc":
        base_expr = (_omml_child_expr(node, "e") or "").strip()
        if not base_expr:
            return ""
        acc_pr = _omml_child(node, "accPr")
        acc_chr = _omml_attr_val(_omml_child(acc_pr, "chr"), "")
        acc_map = {
            "̂": "\\hat",
            "ˆ": "\\hat",
            "̃": "\\tilde",
            "̄": "\\overline",
            "¯": "\\overline",
            "⃗": "\\vec",
            "→": "\\vec",
            "̈": "\\ddot",
            "̇": "\\dot",
            "∠": "\\angle",
        }
        cmd = acc_map.get(acc_chr, "")
        # In many Vietnamese geometry documents, OMML <m:acc> appears without
        # explicit <m:chr>. Heuristic:
        # - 2 letters (AB): segment/canh => overline
        # - 3 letters (ABC, xAy): angle notation => angle
        if not acc_chr:
            compact = re.sub(r"\s+", "", base_expr)
            if re.fullmatch(r"[A-Za-z]{2}", compact):
                return f"\\overline{{{base_expr}}}"
            if re.fullmatch(r"[A-Za-z]{3}", compact):
                return f"\\angle {base_expr}"
            return f"\\overline{{{base_expr}}}"
        if cmd == "\\angle":
            return f"\\angle {base_expr}"
        if cmd:
            return f"{cmd}{{{base_expr}}}"
        return base_expr

    if tag == "bar":
        body = (_omml_child_expr(node, "e") or "").strip()
        if not body:
            return ""
        pos = _omml_attr_val(_omml_child(_omml_child(node, "barPr"), "pos"), "").lower()
        if pos in {"bot", "under"}:
            return f"\\underline{{{body}}}"
        return f"\\overline{{{body}}}"

    if tag == "func":
        fname_raw = (_omml_child_expr(node, "fName") or "").strip()
        body = (_omml_child_expr(node, "e") or "").strip()
        fn_map = {
            "sin": "\\sin",
            "cos": "\\cos",
            "tan": "\\tan",
            "cot": "\\cot",
            "sec": "\\sec",
            "csc": "\\csc",
            "ln": "\\ln",
            "log": "\\log",
            "lim": "\\lim",
            "max": "\\max",
            "min": "\\min",
        }
        fname_tex = fn_map.get(fname_raw.lower(), fname_raw)
        if not body:
            return fname_tex
        if fname_tex.startswith("\\"):
            return f"{fname_tex}\\left({body}\\right)"
        return f"{fname_tex}({body})"

    if tag in {"limLow", "limUpp"}:
        base = (_omml_child_expr(node, "e") or "").strip()
        lim = (_omml_child_expr(node, "lim") or "").strip()
        if not base:
            return lim
        if not lim:
            return base
        if tag == "limLow":
            return f"{base}_{{{lim}}}"
        return f"{base}^{{{lim}}}"

    if tag == "nary":
        nary_pr = _omml_child(node, "naryPr")
        op_chr = _omml_attr_val(_omml_child(nary_pr, "chr"), "")
        op_map = {
            "∑": "\\sum",
            "∏": "\\prod",
            "∫": "\\int",
            "∮": "\\oint",
            "⋃": "\\bigcup",
            "⋂": "\\bigcap",
            "⋁": "\\bigvee",
            "⋀": "\\bigwedge",
        }
        op = op_map.get(op_chr, op_chr or "\\sum")
        sub = (_omml_child_expr(node, "sub") or "").strip()
        sup = (_omml_child_expr(node, "sup") or "").strip()
        body = (_omml_child_expr(node, "e") or "").strip()
        op_tex = op
        if sub:
            op_tex += f"_{{{sub}}}"
        if sup:
            op_tex += f"^{{{sup}}}"
        if body:
            return f"{op_tex} {body}"
        return op_tex

    if tag == "d":
        body = (_omml_child_expr(node, "e") or "").strip()
        if not body:
            return ""
        d_pr = _omml_child(node, "dPr")
        beg = _omml_attr_val(_omml_child(d_pr, "begChr"), "(")
        end = _omml_attr_val(_omml_child(d_pr, "endChr"), ")")
        beg_tex = _omml_delim_char_to_tex(beg)
        end_tex = _omml_delim_char_to_tex(end)
        return f"\\left{beg_tex}{body}\\right{end_tex}"

    if tag == "m":
        rows = []
        for mr in _omml_children(node, "mr"):
            cells = []
            for cell in list(mr):
                c_tag = _omml_local_name(cell)
                if c_tag in {"e", "mtd"}:
                    cell_expr = (_omml_expr_to_tex(cell) or "").strip()
                    if cell_expr:
                        cells.append(cell_expr)
            if cells:
                rows.append(" & ".join(cells))
        if rows:
            return "\\begin{bmatrix}" + " \\\\ ".join(rows) + "\\end{bmatrix}"

    if tag in {"oMathPara", "oMath", "e", "num", "den", "deg", "sub", "sup", "fName", "lim"}:
        chunks = [_omml_expr_to_tex(child) for child in list(node)]
        return "".join(chunk for chunk in chunks if chunk)

    parts = []
    for child in list(node):
        chunk = _omml_expr_to_tex(child)
        if chunk:
            parts.append(chunk)
    if parts:
        return "".join(parts)
    return node.text or ""


def _normalize_tex(expr: str) -> str:
    s = (expr or "").strip()
    if not s:
        return ""
    s = s.replace("°", "^{\\circ}")
    s = s.replace("−", "-")
    s = s.replace("–", "-")
    s = s.replace("—", "-")
    s = s.replace("×", "\\times ")
    s = s.replace("÷", "\\div ")
    s = s.replace("≤", "\\le ")
    s = s.replace("≥", "\\ge ")
    s = s.replace("≠", "\\ne ")
    s = s.replace("±", "\\pm ")
    s = s.replace("∞", "\\infty ")
    s = s.replace("∈", "\\in ")
    s = s.replace("∉", "\\notin ")
    s = s.replace("∩", "\\cap ")
    s = s.replace("∪", "\\cup ")
    s = s.replace("∅", "\\varnothing ")
    s = s.replace("\u00a0", " ")
    s = re.sub(r"[ \t]+", " ", s).strip()
    return s


def _convert_metafile_to_png_base64(raw: bytes, ext: str) -> str:
    key = f"{ext}:{hashlib.sha1(raw).hexdigest()}"
    cached = _METAFILE_PNG_CACHE.get(key)
    if cached:
        return cached

    fd_in = None
    fd_out = None
    in_path = ""
    out_path = ""
    try:
        fd_in, in_path = tempfile.mkstemp(suffix=ext)
        fd_out, out_path = tempfile.mkstemp(suffix=".png")
        os.close(fd_in)
        os.close(fd_out)
        fd_in = None
        fd_out = None

        with open(in_path, "wb") as f:
            f.write(raw)

        safe_in = in_path.replace("'", "''")
        safe_out = out_path.replace("'", "''")
        ps_script = (
            "Add-Type -AssemblyName System.Drawing; "
            f"$img=[System.Drawing.Image]::FromFile('{safe_in}'); "
            "try { "
            "$srcW=[double][Math]::Max($img.Width,1); "
            "$srcH=[double][Math]::Max($img.Height,1); "
            "$scale=4.0; "
            "$targetW=[int][Math]::Ceiling($srcW*$scale); "
            "$targetH=[int][Math]::Ceiling($srcH*$scale); "
            "$longest=[double][Math]::Max($targetW,$targetH); "
            "if ($longest -lt 720.0) { "
            "$boost=720.0/$longest; "
            "$targetW=[int][Math]::Ceiling($targetW*$boost); "
            "$targetH=[int][Math]::Ceiling($targetH*$boost); "
            "} "
            "$targetW=[Math]::Max($targetW,1); "
            "$targetH=[Math]::Max($targetH,1); "
            "$bmp = New-Object System.Drawing.Bitmap($targetW,$targetH,[System.Drawing.Imaging.PixelFormat]::Format32bppPArgb); "
            "$bmp.SetResolution(300,300); "
            "$g=[System.Drawing.Graphics]::FromImage($bmp); "
            "try { "
            "$g.Clear([System.Drawing.Color]::Transparent); "
            "$g.CompositingQuality=[System.Drawing.Drawing2D.CompositingQuality]::HighQuality; "
            "$g.InterpolationMode=[System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic; "
            "$g.SmoothingMode=[System.Drawing.Drawing2D.SmoothingMode]::AntiAlias; "
            "$g.PixelOffsetMode=[System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality; "
            "$g.TextRenderingHint=[System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit; "
            "$srcRect = New-Object System.Drawing.RectangleF(0,0,[single]$srcW,[single]$srcH); "
            "$dstRect = New-Object System.Drawing.RectangleF(0,0,[single]$targetW,[single]$targetH); "
            "$g.DrawImage($img,$dstRect,$srcRect,[System.Drawing.GraphicsUnit]::Pixel); "
            f"$bmp.Save('{safe_out}', [System.Drawing.Imaging.ImageFormat]::Png); "
            "} finally { $g.Dispose(); $bmp.Dispose(); } "
            "} finally { $img.Dispose(); }"
        )
        cmd = [
            "C:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            ps_script,
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=12)
        if proc.returncode != 0 or not os.path.exists(out_path):
            return ""

        with open(out_path, "rb") as f:
            png_b64 = base64.b64encode(f.read()).decode("ascii")
        if png_b64:
            _METAFILE_PNG_CACHE[key] = png_b64
        return png_b64
    except Exception:
        return ""
    finally:
        if fd_in is not None:
            try:
                os.close(fd_in)
            except Exception:
                pass
        if fd_out is not None:
            try:
                os.close(fd_out)
            except Exception:
                pass
        if in_path and os.path.exists(in_path):
            try:
                os.remove(in_path)
            except Exception:
                pass
        if out_path and os.path.exists(out_path):
            try:
                os.remove(out_path)
            except Exception:
                pass


def _read_docx_html_with_math(file_path: str) -> str:
    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            xml_content = zf.read("word/document.xml")
            rel_map: dict[str, str] = {}
            zip_names = set(zf.namelist())
            media_blob_map: Dict[str, bytes] = {}
            for name in zip_names:
                if name.startswith("word/media/"):
                    try:
                        media_blob_map[name] = zf.read(name)
                    except Exception:
                        continue
            try:
                rel_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
                for rel in rel_root.findall(_rel_ns("Relationship")):
                    rid = rel.attrib.get("Id", "")
                    target = rel.attrib.get("Target", "")
                    if rid and target:
                        rel_map[rid] = target
            except Exception:
                rel_map = {}
    except Exception:
        plain = _read_docx_text(file_path)
        return "<br>".join(html_lib.escape(line) for line in plain.splitlines())

    root = ET.fromstring(xml_content)
    ns = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    }

    def _zip_path_from_rel_target(target: str) -> str:
        t = str(target or "").strip()
        if not t:
            return ""
        if t.startswith("/"):
            return t.lstrip("/")
        if t.startswith("word/"):
            return t
        return f"word/{t}"

    def _inline_equation_object_html(run_object: ET.Element) -> str:
        rid = ""
        for node in run_object.iter():
            if node.tag.split("}")[-1] == "imagedata":
                for attr_key, attr_val in node.attrib.items():
                    if str(attr_key).split("}")[-1] == "id":
                        rid = str(attr_val)
                        break
                if rid:
                    break
        if not rid:
            return '<span style="font-style:italic;color:#6b7280;">[công thức]</span>'

        target = rel_map.get(rid, "")
        if not target:
            return '<span style="font-style:italic;color:#6b7280;">[công thức]</span>'

        zip_path = _zip_path_from_rel_target(target)
        if not zip_path or zip_path not in zip_names:
            return '<span style="font-style:italic;color:#6b7280;">[công thức]</span>'

        ext = Path(zip_path).suffix.lower()
        mime_map = {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".bmp": "image/bmp",
            ".svg": "image/svg+xml",
        }
        mime = mime_map.get(ext, "")
        src = ""
        raw = media_blob_map.get(zip_path, b"")
        if mime:
            try:
                if not raw:
                    return '<span style="font-style:italic;color:#6b7280;">[công thức]</span>'
                b64 = base64.b64encode(raw).decode("ascii")
                src = f"data:{mime};base64,{b64}"
            except Exception:
                src = ""
        elif ext in {".wmf", ".emf"}:
            try:
                if not raw:
                    return '<span style="font-style:italic;color:#6b7280;">[công thức]</span>'
                png_b64 = _convert_metafile_to_png_base64(raw, ext)
                if png_b64:
                    src = f"data:image/png;base64,{png_b64}"
            except Exception:
                src = ""

        if src:
            return (
                f'<img src="{src}" alt="Công thức" '
                f'style="display:inline-block;height:1.45em;vertical-align:-0.28em;" />'
            )
        return '<span style="font-style:italic;color:#6b7280;">[công thức]</span>'

    blocks = []
    # Include paragraphs in tables/textboxes as well, not only direct body children.
    for p in root.findall(".//w:body//w:p", ns):
        parts = []
        for child in list(p):
            tag = child.tag.split("}")[-1]
            if tag == "r":
                run_parts = []
                for run_child in list(child):
                    run_tag = run_child.tag.split("}")[-1]
                    if run_tag == "t":
                        if run_child.text:
                            run_parts.append(html_lib.escape(run_child.text))
                    elif run_tag == "tab":
                        run_parts.append("&emsp;")
                    elif run_tag == "br":
                        run_parts.append("<br/>")
                    elif run_tag == "object":
                        run_parts.append(_inline_equation_object_html(run_child))
                    elif run_tag == "sym":
                        char_hex = ""
                        for k, v in run_child.attrib.items():
                            if str(k).split("}")[-1] == "char":
                                char_hex = str(v).strip()
                                break
                        if char_hex:
                            try:
                                run_parts.append(html_lib.escape(chr(int(char_hex, 16))))
                            except ValueError:
                                pass
                    elif run_tag in {"oMath", "oMathPara"}:
                        expr = _normalize_tex(_omml_expr_to_tex(run_child))
                        if expr:
                            run_parts.append(f"\\({expr}\\)")
                run_text = "".join(run_parts)
                if run_text:
                    parts.append(run_text)
            elif tag in {"oMath", "oMathPara"}:
                expr = _normalize_tex(_omml_expr_to_tex(child))
                if expr:
                    parts.append(f"\\({expr}\\)")
            elif tag == "hyperlink":
                text = "".join((t.text or "") for t in child.findall(".//w:t", ns))
                if text:
                    parts.append(html_lib.escape(text))

        line = "".join(parts).strip()
        if line:
            blocks.append(f"<p>{line}</p>")

    return "\n".join(blocks) if blocks else ""


def _submission_exam_dir(username: str, exam_id: str) -> Path:
    safe_user = (username or "unknown").strip() or "unknown"
    safe_user_dir = _safe_folder_name(safe_user, "unknown")
    school_name, homeroom_class = _student_school_and_class(safe_user)
    if not school_name:
        raise ValueError("Hoc sinh chua cap nhat truong. Vui long cap nhat ho so.")
    school_dir_name = _safe_folder_name(school_name, "Truong")
    class_dir_name = _safe_folder_name(homeroom_class, "Lop")
    safe_exam = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(exam_id or "home")).strip("._") or "home"
    return (
        Path(__file__).parent
        / "submissions"
        / "_by_school"
        / school_dir_name
        / class_dir_name
        / safe_user_dir
        / f"exam_{safe_exam}"
    )


def _safe_folder_name(value: str, fallback: str) -> str:
    raw = str(value or "").strip()
    if not raw:
        return fallback
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1F]+', "_", raw)
    safe = safe.strip(" .")
    return safe or fallback


def _student_school_and_class(username: str) -> tuple[str, str]:
    user_key = str(username or "").strip().lower()
    if not user_key:
        return "", ""

    path = _hs_accounts_path()
    if not path.exists():
        return "", ""

    try:
        accounts = _parse_hs_accounts_xlsx(path.read_bytes())
    except Exception as exc:
        logger.warning(f"Khong doc duoc file account HS de gom theo truong: {exc}")
        return "", ""

    for account in accounts:
        if str(account.get("username", "")).strip().lower() == user_key:
            school = str(account.get("schoolName", "")).strip()
            homeroom_class = str(account.get("homeroomClass", "")).strip()
            return school, homeroom_class
    return "", ""


def _sync_user_submission_to_school_group(username: str) -> tuple[bool, str]:
    submissions_dir = Path(__file__).parent / "submissions"
    user_dir_name = _safe_folder_name(username, "unknown")
    source_user_dir = submissions_dir / user_dir_name
    if not source_user_dir.exists():
        return False, f"Khong tim thay du lieu submissions cho user '{username}'"

    school_name, homeroom_class = _student_school_and_class(username)
    if not school_name:
        return False, f"User '{username}' chua co truong de tao nhom _by_school"
    school_dir_name = _safe_folder_name(school_name, "Truong")
    class_dir_name = _safe_folder_name(homeroom_class, "Lop")
    group_root = submissions_dir / "_by_school"

    target_user_dir = group_root / school_dir_name / class_dir_name / user_dir_name
    target_user_dir.parent.mkdir(parents=True, exist_ok=True)

    if target_user_dir.exists():
        shutil.rmtree(target_user_dir)
    shutil.copytree(source_user_dir, target_user_dir)
    return True, str(target_user_dir)


def rebuild_submissions_by_school() -> tuple[int, int]:
    submissions_dir = Path(__file__).parent / "submissions"
    group_root = submissions_dir / "_by_school"
    if group_root.exists():
        shutil.rmtree(group_root)
    group_root.mkdir(parents=True, exist_ok=True)

    ok_count = 0
    total = 0
    for child in submissions_dir.iterdir():
        if not child.is_dir():
            continue
        if child.name == "_by_school":
            continue
        total += 1
        ok, _ = _sync_user_submission_to_school_group(child.name)
        if ok:
            ok_count += 1
    return ok_count, total


def _remove_submission_data_for_user(username: str) -> int:
    submissions_dir = Path(__file__).parent / "submissions"
    removed_count = 0
    user_dir_name = _safe_folder_name(username, "unknown")

    # Dọn cả cấu trúc cũ (nếu còn) để không sót dữ liệu
    legacy_user_dir = submissions_dir / user_dir_name
    if legacy_user_dir.exists() and legacy_user_dir.is_dir():
        shutil.rmtree(legacy_user_dir)
        removed_count += 1

    by_school_root = submissions_dir / "_by_school"
    if by_school_root.exists() and by_school_root.is_dir():
        for folder in by_school_root.rglob("*"):
            if folder.is_dir() and folder.name == user_dir_name:
                shutil.rmtree(folder)
                removed_count += 1

        # Dọn các thư mục rỗng sau khi xóa user
        for folder in sorted(by_school_root.rglob("*"), key=lambda p: len(p.parts), reverse=True):
            if folder.is_dir():
                try:
                    folder.rmdir()
                except OSError:
                    pass

    return removed_count


def _append_chat_log(username: str, exam_id: str, message: str, reply: str, is_error: bool = False) -> None:
    safe_user = (username or "unknown").strip() or "unknown"
    history_file = _submission_exam_dir(safe_user, exam_id) / "chat_history.txt"
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    status = "ERROR" if is_error else "OK"
    block = [
        f"[{stamp}] user={safe_user} exam={exam_id or 'home'} status={status}",
        f"Q: {message}",
        f"A: {reply}",
        "-" * 60,
        "",
    ]
    history_file.parent.mkdir(parents=True, exist_ok=True)
    with history_file.open("a", encoding="utf-8") as f:
        f.write("\n".join(block))


def analyze_xlsx_bytes(data: bytes) -> dict:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        shared = _shared_strings(zf)
        sheet_map = _sheet_paths(zf)
        sheet_names = list(sheet_map.keys())

        data_sheet_name = _pick_sheet(sheet_names, ["Data", "Đánh giá chi tiết"])
        summary_sheet_name = _pick_sheet(sheet_names, ["Đánh giá sơ lược", "Summary"])

        if not data_sheet_name:
            raise ValueError("Khong tim thay sheet du lieu chi tiet (Data).")

        data_rows = _read_sheet_rows(zf, sheet_map[data_sheet_name], shared)
        if not data_rows:
            raise ValueError("Sheet Data khong co du lieu.")

        headers = data_rows[0]
        idx_name = _find_col(headers, ["Họ và tên", "Ho va ten", "Tên", "Ten"])
        idx_id = _find_col(headers, ["Mã học sinh", "Ma hoc sinh", "Student ID"])
        idx_interaction = _find_col(headers, ["Lần tương tác", "Lan tuong tac", "Interaction"])
        idx_qid = _find_col(headers, ["Mã câu hỏi", "Ma cau hoi", "Question ID"])
        idx_purpose = _find_col(headers, ["Mục đích prompt", "Muc dich prompt", "Mục đích"])
        idx_qtype = _find_col(headers, ["Loại câu hỏi", "Loai cau hoi"])
        idx_role = _find_col(headers, ["Vai trò của AI", "Vai tro cua AI", "Vai trò AI"])
        idx_time = _find_col(headers, ["Thời điểm hỏi", "Thoi diem hoi", "Thời gian"])
        idx_level = _find_col(headers, ["Mức độ", "Muc do", "Level"])

        critical = [idx_name, idx_id, idx_interaction, idx_purpose, idx_role, idx_level]
        if any(i < 0 for i in critical):
            raise ValueError("Sheet Data thieu cot bat buoc. Hay kiem tra tieu de cot.")

        raw_data = []
        for row in data_rows[1:]:
            def val(i):
                return row[i].strip() if i >= 0 and i < len(row) else ""

            sid = val(idx_id)
            if not sid:
                continue

            raw_data.append(
                {
                    "name": val(idx_name),
                    "id": sid,
                    "interaction": _safe_int(val(idx_interaction)),
                    "qid": val(idx_qid),
                    "purpose": val(idx_purpose),
                    "qtype": val(idx_qtype),
                    "role": val(idx_role),
                    "time": val(idx_time),
                    "level": _safe_int(val(idx_level)),
                }
            )

        summary_data = []
        if summary_sheet_name:
            summary_rows = _read_sheet_rows(zf, sheet_map[summary_sheet_name], shared)
            if summary_rows:
                sh = summary_rows[0]
                s_idx_name = _find_col(sh, ["Họ và tên", "Ho va ten", "Tên", "Ten"])
                s_idx_id = _find_col(sh, ["Mã học sinh", "Ma hoc sinh", "Student ID"])
                s_idx_avg = _find_col(sh, ["Thời gian TB mỗi lần tương tác (phút)", "Thoi gian TB moi lan tuong tac (phut)", "avg time"])
                s_idx_prompts = _find_col(sh, ["Tổng số prompt trước khi nộp bài", "Tong so prompt truoc khi nop bai", "prompts"])
                s_idx_score = _find_col(sh, ["Điểm trên hệ thống", "Diem tren he thong", "score"])

                for row in summary_rows[1:]:
                    def sval(i):
                        return row[i].strip() if i >= 0 and i < len(row) else ""

                    sid = sval(s_idx_id)
                    if not sid:
                        continue

                    summary_data.append(
                        {
                            "id": sid,
                            "name": sval(s_idx_name),
                            "avgMinutes": _safe_float(sval(s_idx_avg)),
                            "prompts": _safe_int(sval(s_idx_prompts)),
                            "score": _safe_float(sval(s_idx_score)),
                        }
                    )

        if not summary_data:
            summary_data = _build_summary_from_raw(raw_data)

        raw_data = sorted(raw_data, key=lambda x: (x["id"], x["interaction"]))

        return {
            "rawData": raw_data,
            "summaryData": sorted(summary_data, key=lambda x: x["id"]),
            "meta": {
                "sheetNames": sheet_names,
                "totalPrompts": len(raw_data),
                "students": len({r["id"] for r in raw_data}),
            },
        }


@app.get("/")
def home():
    return send_file("giaovien.html")


@app.route("/api/analyze", methods=["POST", "OPTIONS"])
def analyze_file():
    if request.method == "OPTIONS":
        return ("", 204)

    upload = request.files.get("file")
    if upload is None or upload.filename == "":
        return jsonify({"error": "Ban chua chon file."}), 400
    if not upload.filename.lower().endswith(".xlsx"):
        return jsonify({"error": "Chi ho tro file .xlsx"}), 400

    try:
        payload = analyze_xlsx_bytes(upload.read())
        return jsonify(payload)
    except zipfile.BadZipFile:
        return jsonify({"error": "File khong dung dinh dang Excel .xlsx hop le."}), 400
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception:
        return jsonify({"error": "Khong the phan tich file. Hay kiem tra du lieu dau vao."}), 500


@app.get("/exam/<int:exam_id>")
def get_exam(exam_id: int):
    exam_files = {
        1: Path("Đề số 1") / "Đề số 1.docx",
        2: Path("Đề số 2") / "Đề số 2.docx",
        3: Path("Đề số 3") / "Đề số 3.docx",
        4: Path("Đề số 4") / "Đề số 4.docx",
        5: Path("Đề số 5") / "Đề số 5.docx",
        6: Path("Đề số 6") / "Đề số 6.docx",
    }
    if exam_id in exam_files:
        file_path = Path(__file__).parent / exam_files[exam_id]
        if not file_path.exists():
            return "File đề thi không tồn tại", 404
        content = _read_docx_text(str(file_path))
        html = f"""
        <!DOCTYPE html>
        <html lang="vi">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>Đề số {exam_id}</title>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; }}
                pre {{ white-space: pre-wrap; }}
            </style>
        </head>
        <body>
            <h1>Đề số {exam_id}</h1>
            <pre>{content}</pre>
            <a href="hocsinh.html">Quay lại</a>
        </body>
        </html>
        """
        return html
    else:
        return f"Đề số {exam_id} chưa có", 404


@app.get("/api/exam-content/<int:exam_id>")
def get_exam_content(exam_id: int):
    """API endpoint để lấy nội dung file đề thi"""
    logger.info(f"📖 REQUEST: GET /api/exam-content/{exam_id}")
    
    exam_files = {
        1: Path("Đề số 1") / "Đề số 1.docx",
        2: Path("Đề số 2") / "Đề số 2.docx",
        3: Path("Đề số 3") / "Đề số 3.docx",
        4: Path("Đề số 4") / "Đề số 4.docx",
        5: Path("Đề số 5") / "Đề số 5.docx",
        6: Path("Đề số 6") / "Đề số 6.docx",
    }
    
    if exam_id not in exam_files:
        logger.warning(f"⚠️  Đề số {exam_id} không tồn tại trong danh sách")
        return jsonify({"error": f"Đề số {exam_id} không tồn tại"}), 404
    
    file_path = Path(__file__).parent / exam_files[exam_id]
    logger.debug(f"   📁 Tìm kiếm file: {file_path}")
    
    if not file_path.exists():
        logger.error(f"❌ File không tồn tại: {file_path}")
        return jsonify({"error": f"File đề số {exam_id} không tồn tại"}), 404
    
    logger.debug(f"   ✓ File tìm thấy ({file_path.stat().st_size} bytes)")
    
    try:
        logger.debug(f"   📖 Đang đọc nội dung từ file...")
        content = _read_docx_text(str(file_path))
        content_html = _read_docx_html_with_math(str(file_path))
        logger.info(f"✅ SUCCESS: Loaded exam {exam_id} content ({len(content)} chars)")
        return jsonify({"ok": True, "exam_id": exam_id, "content": content, "content_html": content_html})
    except Exception as e:
        logger.error(f"❌ ERROR reading file: {type(e).__name__}: {str(e)}")
        return jsonify({"error": f"Lỗi đọc file: {str(e)}"}), 500


@app.get("/api/exam-content/<int:exam_id>/hint/<int:hint_id>")
def get_exam_hint_content(exam_id: int, hint_id: int):
    logger.info(f"💡 REQUEST: GET /api/exam-content/{exam_id}/hint/{hint_id}")
    
    hint_files = {
        1: {
            1: Path("Đề số 1") / "Nút 1.docx",
            2: Path("Đề số 1") / "Nút 2.docx",
            4: Path("Đề số 1") / "Nút 4.docx",
        },
        2: {
            1: Path("Đề số 2") / "Nút 1.docx",
            2: Path("Đề số 2") / "Nút 2.docx",
            4: Path("Đề số 2") / "Nút 4.docx",
        },
        3: {
            1: Path("Đề số 3") / "Nút 1.docx",
            2: Path("Đề số 3") / "Nút 2.docx",
            4: Path("Đề số 3") / "Nút 4.docx",
        },
        4: {
            1: Path("Đề số 4") / "Nút 1.docx",
            2: Path("Đề số 4") / "Nút 2.docx",
            4: Path("Đề số 4") / "Nút 4.docx",
        },
        5: {
            1: Path("Đề số 5") / "Nút 1.docx",
            2: Path("Đề số 5") / "Nút 2.docx",
            4: Path("Đề số 5") / "Nút 4.docx",
        },
        6: {
            1: Path("Đề số 6") / "Nút 1.docx",
            2: Path("Đề số 6") / "Nút 2.docx",
            4: Path("Đề số 6") / "Nút 4.docx",
        },
    }

    exam_hints = hint_files.get(exam_id)
    if not exam_hints or hint_id not in exam_hints:
        logger.warning(f"⚠️  Gợi ý {hint_id} của đề số {exam_id} không tồn tại")
        return jsonify({"error": f"Gợi ý {hint_id} của đề số {exam_id} không tồn tại"}), 404

    file_path = Path(__file__).parent / exam_hints[hint_id]
    logger.debug(f"   📁 Tìm kiếm file: {file_path}")
    
    if not file_path.exists():
        logger.error(f"❌ File không tồn tại: {file_path}")
        return jsonify({"error": f"File gợi ý {hint_id} của đề số {exam_id} không tồn tại"}), 404

    try:
        logger.debug(f"   📖 Đang đọc nội dung gợi ý...")
        content = _read_docx_text(str(file_path))
        content_html = _read_docx_html_with_math(str(file_path))
        logger.info(f"✅ SUCCESS: Loaded hint {hint_id} for exam {exam_id} ({len(content)} chars)")
        return jsonify({"ok": True, "exam_id": exam_id, "hint_id": hint_id, "content": content, "content_html": content_html})
    except Exception as e:
        logger.error(f"❌ ERROR reading hint file: {type(e).__name__}: {str(e)}")
        return jsonify({"error": f"Lỗi đọc file gợi ý: {str(e)}"}), 500


def _hint3_folder_for_exam(exam_id: int) -> Path | None:
    if exam_id not in {1, 2, 3, 4, 5, 6}:
        return None

    exam_root = Path(f"Đề số {exam_id}")
    base_dir = Path(__file__).parent
    candidates = [
        exam_root / "Nút 3",
        exam_root / "Nút số 3",
        exam_root / "Nut 3",
        exam_root / "Nut so 3",
    ]

    existing = [folder for folder in candidates if (base_dir / folder).exists()]
    if not existing:
        # Keep a deterministic fallback path for clear error logs downstream.
        return candidates[0]

    def score_folder(folder: Path) -> tuple[int, float]:
        abs_folder = base_dir / folder
        score = 0
        for idx in range(1, 5):
            if (abs_folder / f"Nút 3.{idx}.docx").exists():
                score += 1
            if (abs_folder / f"Nút 3.{idx}FB.docx").exists():
                score += 1
        return score, abs_folder.stat().st_mtime

    # Prefer the folder containing the fullest Hint 3 set; tie-break by latest update.
    return max(existing, key=score_folder)


def _hint3_files_for_exam(exam_id: int, feedback: bool = False) -> Dict[str, Path]:
    folder = _hint3_folder_for_exam(exam_id)
    if folder is None:
        return {}

    suffix = "FB" if feedback else ""
    return {
        f"3.{idx}": folder / f"Nút 3.{idx}{suffix}.docx"
        for idx in range(1, 5)
    }


@app.get("/api/exam-content/<int:exam_id>/hint3-feedback/<option_id>")
def get_exam_hint3_feedback(exam_id: int, option_id: str):
    logger.info(f"💬 REQUEST: GET /api/exam-content/{exam_id}/hint3-feedback/{option_id}")

    option_key = str(option_id).strip().lower()
    exam_feedback = _hint3_files_for_exam(exam_id, feedback=True)
    if not exam_feedback or option_key not in exam_feedback:
        logger.warning(f"⚠️  Feedback hint 3 option {option_key} của đề số {exam_id} không tồn tại")
        return jsonify({"error": f"Feedback cho lựa chọn {option_key} của đề số {exam_id} không tồn tại"}), 404

    file_path = Path(__file__).parent / exam_feedback[option_key]
    logger.debug(f"   📁 Tìm kiếm file: {file_path}")

    if not file_path.exists():
        logger.error(f"❌ File feedback không tồn tại: {file_path}")
        return jsonify({"error": f"File feedback cho lựa chọn {option_key} của đề số {exam_id} không tồn tại"}), 404

    try:
        logger.debug("   📖 Đang đọc nội dung feedback gợi ý...")
        content = _read_docx_text(str(file_path))
        content_html = _read_docx_html_with_math(str(file_path))
        logger.info(f"✅ SUCCESS: Loaded hint3 feedback {option_key} for exam {exam_id} ({len(content)} chars)")
        return jsonify({
            "ok": True,
            "exam_id": exam_id,
            "option_id": option_key,
            "content": content,
            "content_html": content_html
        })
    except Exception as e:
        logger.error(f"❌ ERROR reading hint3 feedback file: {type(e).__name__}: {str(e)}")
        return jsonify({"error": f"Lỗi đọc file feedback gợi ý: {str(e)}"}), 500


@app.get("/api/exam-content/<int:exam_id>/hint3-options")
def get_exam_hint3_options(exam_id: int):
    logger.info(f"🧩 REQUEST: GET /api/exam-content/{exam_id}/hint3-options")

    exam_options = _hint3_files_for_exam(exam_id, feedback=False)
    if not exam_options:
        logger.warning(f"⚠️  Danh sách lựa chọn Nút 3 của đề số {exam_id} không tồn tại")
        return jsonify({"error": f"Danh sách lựa chọn Nút 3 của đề số {exam_id} không tồn tại"}), 404

    options_payload = []
    try:
        for option_id, relative_path in exam_options.items():
            file_path = Path(__file__).parent / relative_path
            if not file_path.exists():
                logger.warning(f"⚠️  File lựa chọn {option_id} không tồn tại: {file_path}")
                continue
            content = _read_docx_text(str(file_path)).strip()
            first_line = next((line.strip() for line in content.splitlines() if line.strip()), "")
            label = first_line or f"Lựa chọn {option_id}"
            options_payload.append({
                "id": option_id,
                "label": label
            })

        options_payload.sort(key=lambda item: item["id"])
        logger.info(f"✅ SUCCESS: Loaded {len(options_payload)} options for hint 3 exam {exam_id}")
        return jsonify({
            "ok": True,
            "exam_id": exam_id,
            "options": options_payload
        })
    except Exception as e:
        logger.error(f"❌ ERROR reading hint3 option files: {type(e).__name__}: {str(e)}")
        return jsonify({"error": f"Lỗi đọc file lựa chọn gợi ý: {str(e)}"}), 500


@app.route("/api/hs-accounts/save", methods=["POST", "OPTIONS"])
def save_hs_accounts():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    file_base64 = (payload.get("fileBase64") or "").strip()
    if not file_base64:
        return jsonify({"error": "Thieu noi dung file Excel (base64)."}), 400

    if "," in file_base64:
        file_base64 = file_base64.split(",", 1)[1]

    try:
        raw = base64.b64decode(file_base64, validate=True)
    except (binascii.Error, ValueError):
        return jsonify({"error": "Noi dung base64 khong hop le."}), 400

    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            if "xl/workbook.xml" not in zf.namelist():
                return jsonify({"error": "Noi dung khong phai file .xlsx hop le."}), 400
    except zipfile.BadZipFile:
        return jsonify({"error": "Noi dung khong phai file .xlsx hop le."}), 400

    # So sánh trước/sau để xóa sạch dữ liệu submissions của học sinh bị xóa tài khoản
    old_usernames = set()
    old_path = _hs_accounts_path()
    if old_path.exists():
        try:
            old_accounts = _parse_hs_accounts_xlsx(old_path.read_bytes())
            old_usernames = {
                str(acc.get("username", "")).strip().lower()
                for acc in old_accounts
                if str(acc.get("username", "")).strip()
            }
        except Exception:
            old_usernames = set()

    try:
        new_accounts = _parse_hs_accounts_xlsx(raw)
    except Exception:
        return jsonify({"error": "Noi dung file hoc sinh khong hop le."}), 400

    new_usernames = {
        str(acc.get("username", "")).strip().lower()
        for acc in new_accounts
        if str(acc.get("username", "")).strip()
    }
    removed_usernames = sorted(old_usernames - new_usernames)

    ok, result = _write_accounts_file(raw, [HS_ACCOUNTS_FILE, HS_ACCOUNTS_LEGACY_FILE])
    if ok:
        removed_folders = 0
        for removed_username in removed_usernames:
            try:
                removed_folders += _remove_submission_data_for_user(removed_username)
            except Exception as exc:
                logger.warning(f"Khong xoa het du lieu submissions cua user '{removed_username}': {exc}")

        return jsonify(
            {
                "ok": True,
                "fileName": result,
                "size": len(raw),
                "removedStudents": removed_usernames,
                "removedSubmissionFolders": removed_folders,
            }
        )
    return jsonify({"error": result}), 500


@app.get("/api/hs-accounts")
def get_hs_accounts():
    path = _hs_accounts_path()
    if not path.exists():
        return jsonify(
            {
                "ok": True,
                "fileName": path.name,
                "accounts": [{"fullName": "Hoc sinh mac dinh", "username": "student", "password": "student", "createdAt": "", "sourceOrder": 0}],
            }
        )

    try:
        raw = path.read_bytes()
        accounts = _parse_hs_accounts_xlsx(raw)
    except Exception:
        return jsonify({"error": "Khong doc duoc file accounts_HS.xlsx"}), 500

    if not any(str(a.get("username", "")).lower() == "student" for a in accounts):
        accounts.insert(0, {"fullName": "Hoc sinh mac dinh", "username": "student", "password": "student", "createdAt": "", "sourceOrder": 0})

    return jsonify({"ok": True, "fileName": path.name, "accounts": accounts})


@app.route("/api/gv-accounts/save", methods=["POST", "OPTIONS"])
def save_gv_accounts():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    file_base64 = (payload.get("fileBase64") or "").strip()
    if not file_base64:
        return jsonify({"error": "Thieu noi dung file Excel (base64)."}), 400

    if "," in file_base64:
        file_base64 = file_base64.split(",", 1)[1]

    try:
        raw = base64.b64decode(file_base64, validate=True)
    except (binascii.Error, ValueError):
        return jsonify({"error": "Noi dung base64 khong hop le."}), 400

    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            if "xl/workbook.xml" not in zf.namelist():
                return jsonify({"error": "Noi dung khong phai file .xlsx hop le."}), 400
    except zipfile.BadZipFile:
        return jsonify({"error": "Noi dung khong phai file .xlsx hop le."}), 400

    ok, result = _write_accounts_file(raw, [GV_ACCOUNTS_FILE, GV_ACCOUNTS_LEGACY_FILE])
    if ok:
        return jsonify({"ok": True, "fileName": result, "size": len(raw)})
    return jsonify({"error": result}), 500


@app.get("/api/gv-accounts")
def get_gv_accounts():
    path = _gv_accounts_path()
    if not path.exists():
        return jsonify(
            {
                "ok": True,
                "fileName": path.name,
                "accounts": [{"fullName": "Giao vien mac dinh", "username": "admin", "password": "admin"}],
            }
        )

    try:
        raw = path.read_bytes()
        accounts = _parse_gv_accounts_xlsx(raw)
    except Exception:
        return jsonify({"error": "Khong doc duoc file accounts_GV.xlsx"}), 500

    if not any(str(a.get("username", "")).lower() == "admin" for a in accounts):
        accounts.insert(0, {"fullName": "Giao vien mac dinh", "username": "admin", "password": "admin"})

    return jsonify({"ok": True, "fileName": path.name, "accounts": accounts})


@app.route("/api/exam-access", methods=["GET", "POST", "OPTIONS"])
def exam_access():
    if request.method == "OPTIONS":
        return ("", 204)

    if request.method == "GET":
        config = _load_exam_access_config()
        return jsonify(
            {
                "ok": True,
                "access": config["access"],
                "updatedAt": config["updatedAt"],
                "updatedBy": config["updatedBy"],
            }
        )

    payload = request.get_json(silent=True) or {}
    incoming_access = payload.get("access", {})
    if not isinstance(incoming_access, dict):
        return jsonify({"error": "Du lieu trang thai de khong hop le."}), 400

    default_access = _default_exam_access()
    normalized_access = {}
    for exam_key, default_value in default_access.items():
        normalized_access[exam_key] = bool(incoming_access.get(exam_key, default_value))

    updated_by = str(payload.get("updatedBy", "") or "").strip()
    try:
        _save_exam_access_config(normalized_access, updated_by=updated_by)
    except Exception as exc:
        return jsonify({"error": f"Khong the luu trang thai de: {exc}"}), 500

    saved = _load_exam_access_config()
    return jsonify(
        {
            "ok": True,
            "access": saved["access"],
            "updatedAt": saved["updatedAt"],
            "updatedBy": saved["updatedBy"],
        }
    )


@app.get("/api/exam-submissions")
def get_exam_submissions():
    teacher_username = str(request.args.get("teacherUsername", "")).strip().lower()
    if not _is_teacher_username(teacher_username):
        return jsonify({"error": "Chi tai khoan giao vien moi duoc xem danh sach nop bai."}), 403

    rows = _scan_submission_rows()
    scoreboard = _load_scoreboard_data()
    scores = scoreboard.get("scores", {})
    payload_rows = []
    for row in rows:
        key = _score_entry_key(row.get("username", ""), row.get("examId", ""))
        score_entry = scores.get(key, {}) if isinstance(scores, dict) else {}
        payload_rows.append(
            {
                **row,
                "score": score_entry.get("score"),
                "gradedAt": score_entry.get("updatedAt", ""),
                "gradedBy": score_entry.get("updatedBy", ""),
            }
        )

    return jsonify({"ok": True, "rows": payload_rows})


@app.get("/api/exam-submission-detail")
def get_exam_submission_detail():
    teacher_username = str(request.args.get("teacherUsername", "")).strip().lower()
    if not _is_teacher_username(teacher_username):
        return jsonify({"error": "Chi tai khoan giao vien moi duoc xem chi tiet bai nop."}), 403

    username = str(request.args.get("username", "")).strip()
    exam_id = str(request.args.get("examId", "")).strip()
    if not username or not exam_id:
        return jsonify({"error": "Thieu username hoac examId."}), 400

    exam_dir = _find_submission_exam_dir(username, exam_id)
    if not exam_dir:
        return jsonify({"error": "Khong tim thay thu muc bai nop cho hoc sinh/de thi nay."}), 404

    all_files = [p for p in exam_dir.rglob("*") if p.is_file()]
    all_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)

    def detect_file_type(file_path: Path) -> str:
        name = file_path.name.lower()
        if name.startswith("timing_") and file_path.suffix.lower() == ".json":
            return "timing"
        if name.startswith("answer_") and file_path.suffix.lower() == ".txt":
            return "answer_text"
        if name == "chat_history.txt":
            return "chat_history"
        if file_path.suffix.lower() in {".jpg", ".jpeg", ".png", ".gif", ".webp", ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".zip"}:
            return "upload_file"
        return "other"

    file_items: List[dict] = []
    timing_items: List[dict] = []
    answer_items: List[dict] = []

    for file_path in all_files:
        stat = file_path.stat()
        file_type = detect_file_type(file_path)
        relative_path = file_path.relative_to(exam_dir).as_posix()
        modified_at = datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds")

        file_items.append(
            {
                "name": file_path.name,
                "relativePath": relative_path,
                "sizeBytes": stat.st_size,
                "modifiedAt": modified_at,
                "type": file_type,
            }
        )

        if file_type == "timing":
            timing_payload = {}
            parse_error = ""
            try:
                timing_payload = json.loads(file_path.read_text(encoding="utf-8"))
            except Exception as exc:
                parse_error = str(exc)
            timing_items.append(
                {
                    "name": file_path.name,
                    "relativePath": relative_path,
                    "modifiedAt": modified_at,
                    "data": timing_payload if isinstance(timing_payload, dict) else {},
                    "parseError": parse_error,
                }
            )
        elif file_type == "answer_text":
            answer_text = ""
            read_error = ""
            try:
                answer_text = file_path.read_text(encoding="utf-8")
            except Exception as exc:
                read_error = str(exc)
            answer_items.append(
                {
                    "name": file_path.name,
                    "relativePath": relative_path,
                    "modifiedAt": modified_at,
                    "content": answer_text[:20000],
                    "isTruncated": len(answer_text) > 20000,
                    "readError": read_error,
                }
            )

    summary = next(
        (
            row
            for row in _scan_submission_rows()
            if str(row.get("username", "")).strip().lower() == username.lower()
            and str(row.get("examId", "")).strip() == exam_id
        ),
        {
            "username": username,
            "fullName": username,
            "schoolName": "",
            "homeroomClass": "",
            "examGrade": "",
            "examId": exam_id,
            "submittedAt": datetime.fromtimestamp(exam_dir.stat().st_mtime).isoformat(timespec="seconds"),
            "fileCount": len(all_files),
        },
    )
    scoreboard = _load_scoreboard_data()
    scores = scoreboard.get("scores", {}) if isinstance(scoreboard, dict) else {}
    score_key = _score_entry_key(username, exam_id)
    score_entry = scores.get(score_key, {}) if isinstance(scores, dict) else {}
    summary["score"] = score_entry.get("score")
    summary["gradedAt"] = score_entry.get("updatedAt", "")
    summary["gradedBy"] = score_entry.get("updatedBy", "")

    return jsonify(
        {
            "ok": True,
            "summary": summary,
            "examDir": str(exam_dir),
            "files": file_items,
            "timings": timing_items,
            "answers": answer_items,
        }
    )


@app.get("/api/exam-submission-file")
def download_exam_submission_file():
    teacher_username = str(request.args.get("teacherUsername", "")).strip().lower()
    if not _is_teacher_username(teacher_username):
        return jsonify({"error": "Chi tai khoan giao vien moi duoc tai file bai nop."}), 403

    username = str(request.args.get("username", "")).strip()
    exam_id = str(request.args.get("examId", "")).strip()
    relative_file = str(request.args.get("file", "")).strip()
    if not username or not exam_id or not relative_file:
        return jsonify({"error": "Thieu thong tin username/examId/file."}), 400

    exam_dir = _find_submission_exam_dir(username, exam_id)
    if not exam_dir:
        return jsonify({"error": "Khong tim thay bai nop de tai file."}), 404

    base_dir = exam_dir.resolve()
    requested_file = (base_dir / relative_file).resolve()
    base_dir_text = str(base_dir)
    requested_file_text = str(requested_file)
    if not (requested_file_text == base_dir_text or requested_file_text.startswith(base_dir_text + os.sep)):
        return jsonify({"error": "Duong dan file khong hop le."}), 400
    if not requested_file.exists() or not requested_file.is_file():
        return jsonify({"error": "Khong tim thay file yeu cau."}), 404

    return send_file(requested_file, as_attachment=True, download_name=requested_file.name)


@app.route("/api/exam-scores", methods=["POST", "OPTIONS"])
def upsert_exam_score():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    teacher_username = str(payload.get("teacherUsername", "")).strip().lower()
    if not _is_teacher_username(teacher_username):
        return jsonify({"error": "Chi tai khoan giao vien moi duoc nhap diem."}), 403

    username = str(payload.get("username", "")).strip()
    exam_id = str(payload.get("examId", "")).strip()
    raw_score = payload.get("score")
    if not username or not exam_id:
        return jsonify({"error": "Thieu ten hoc sinh hoac ma de thi."}), 400

    try:
        score = float(raw_score)
    except (TypeError, ValueError):
        return jsonify({"error": "Diem khong hop le. Vui long nhap so tu 0 den 10."}), 400
    if score < 0 or score > 10:
        return jsonify({"error": "Diem chi duoc trong khoang 0 den 10."}), 400

    score = round(score, 2)
    now_utc = datetime.utcnow().replace(microsecond=0).isoformat() + "Z"
    scoreboard = _load_scoreboard_data()
    scores = scoreboard.setdefault("scores", {})
    notifications = scoreboard.setdefault("notifications", {})

    key = _score_entry_key(username, exam_id)
    previous_entry = scores.get(key, {}) if isinstance(scores, dict) else {}
    previous_score = previous_entry.get("score")
    is_changed = previous_score is None or float(previous_score) != score

    scores[key] = {
        "username": username,
        "examId": exam_id,
        "score": score,
        "updatedAt": now_utc,
        "updatedBy": teacher_username,
    }

    pushed_notification = False
    if is_changed:
        user_key = username.lower()
        user_notifications = notifications.get(user_key, [])
        if not isinstance(user_notifications, list):
            user_notifications = []
        message = f"Điểm đề {exam_id} đã được cập nhật: {score}"
        note_seed = f"{user_key}:{exam_id}:{score}:{now_utc}"
        note_id = hashlib.sha1(note_seed.encode("utf-8")).hexdigest()[:14]
        user_notifications.insert(
            0,
            {
                "id": note_id,
                "message": message,
                "examId": exam_id,
                "score": score,
                "createdAt": now_utc,
                "read": False,
            },
        )
        notifications[user_key] = user_notifications[:50]
        pushed_notification = True

    _save_scoreboard_data(scoreboard)
    return jsonify(
        {
            "ok": True,
            "scoreEntry": scores[key],
            "notificationPushed": pushed_notification,
        }
    )


@app.get("/api/student-exam-results")
def get_student_exam_results():
    username = str(request.args.get("username", "")).strip()
    if not username:
        return jsonify({"error": "Thieu ten dang nhap hoc sinh."}), 400

    user_key = username.lower()
    account = _get_student_account(username) or {}
    exam_grade_text = str(account.get("examGrade", "")).strip().lower()
    expected_exam_ids: List[str] = []
    if "10" in exam_grade_text:
        expected_exam_ids = ["4", "5", "6", "backup10"]
    elif "8" in exam_grade_text:
        expected_exam_ids = ["1", "2", "3", "backup8"]

    all_rows = _scan_submission_rows()
    submitted_map: Dict[str, dict] = {}
    for row in all_rows:
        if str(row.get("username", "")).strip().lower() != user_key:
            continue
        exam_id = str(row.get("examId", "")).strip()
        if not exam_id:
            continue
        old = submitted_map.get(exam_id)
        if old is None or str(row.get("submittedAt", "")) > str(old.get("submittedAt", "")):
            submitted_map[exam_id] = row

    scoreboard = _load_scoreboard_data()
    teacher_map = _teacher_account_map()
    scores = scoreboard.get("scores", {})
    notifications = scoreboard.get("notifications", {})
    if not isinstance(scores, dict):
        scores = {}
    if not isinstance(notifications, dict):
        notifications = {}

    score_entries = []
    for score_item in scores.values():
        if not isinstance(score_item, dict):
            continue
        if str(score_item.get("username", "")).strip().lower() == user_key:
            score_entries.append(score_item)

    exam_ids = set(submitted_map.keys())
    exam_ids.update(str(item.get("examId", "")).strip() for item in score_entries if item.get("examId"))
    exam_ids.update(expected_exam_ids)

    results = []
    for exam_id in sorted(exam_ids, key=_exam_sort_key):
        key = _score_entry_key(username, exam_id)
        score_entry = scores.get(key, {}) if isinstance(scores, dict) else {}
        submitted = submitted_map.get(exam_id, {})
        graded_by_username = str(score_entry.get("updatedBy", "") or "").strip()
        graded_by_key = graded_by_username.lower()
        graded_by_name = str(teacher_map.get(graded_by_key, {}).get("fullName", "") or "").strip()
        graded_by_display = graded_by_name or graded_by_username
        results.append(
            {
                "examId": exam_id,
                "submitted": bool(submitted),
                "submittedAt": submitted.get("submittedAt", ""),
                "score": score_entry.get("score"),
                "gradedAt": score_entry.get("updatedAt", ""),
                "gradedBy": graded_by_username,
                "gradedByName": graded_by_name,
                "gradedByDisplay": graded_by_display,
            }
        )

    user_notifications = notifications.get(user_key, [])
    if not isinstance(user_notifications, list):
        user_notifications = []
    unread_count = sum(1 for item in user_notifications if isinstance(item, dict) and not bool(item.get("read", False)))

    return jsonify(
        {
            "ok": True,
            "username": username,
            "results": results,
            "notifications": user_notifications[:20],
            "unreadCount": unread_count,
        }
    )


@app.route("/api/student-notifications/read", methods=["POST", "OPTIONS"])
def mark_student_notifications_read():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    username = str(payload.get("username", "")).strip()
    notification_ids = payload.get("notificationIds", [])
    if not username:
        return jsonify({"error": "Thieu ten dang nhap hoc sinh."}), 400
    if notification_ids is not None and not isinstance(notification_ids, list):
        return jsonify({"error": "Danh sach thong bao khong hop le."}), 400

    user_key = username.lower()
    scoreboard = _load_scoreboard_data()
    notifications = scoreboard.setdefault("notifications", {})
    user_notifications = notifications.get(user_key, [])
    if not isinstance(user_notifications, list):
        user_notifications = []

    target_ids = set(str(item).strip() for item in (notification_ids or []) if str(item).strip())
    for item in user_notifications:
        if not isinstance(item, dict):
            continue
        if target_ids and str(item.get("id", "")).strip() not in target_ids:
            continue
        item["read"] = True

    notifications[user_key] = user_notifications
    _save_scoreboard_data(scoreboard)

    unread_count = sum(1 for item in user_notifications if isinstance(item, dict) and not bool(item.get("read", False)))
    return jsonify({"ok": True, "unreadCount": unread_count})


@app.route("/api/auth/login", methods=["POST", "OPTIONS"])
def auth_login():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    role = str(payload.get("role", "student")).strip().lower()
    username = str(payload.get("username", "")).strip()
    password = str(payload.get("password", "")).strip()

    if role not in {"student", "teacher"}:
        return jsonify({"error": "Vai tro khong hop le."}), 400
    if not username or not password:
        return jsonify({"error": "Vui long nhap day du ten dang nhap va mat khau."}), 400

    if role == "teacher":
        path = _gv_accounts_path()
        default_account = {"fullName": "Giao vien mac dinh", "username": "admin", "password": "admin"}
        parser = _parse_gv_accounts_xlsx
    else:
        path = _hs_accounts_path()
        default_account = {"fullName": "Hoc sinh mac dinh", "username": "student", "password": "student"}
        parser = _parse_hs_accounts_xlsx

    accounts = [default_account]
    if path.exists():
        try:
            accounts = parser(path.read_bytes())
        except Exception:
            return jsonify({"error": "Khong doc duoc du lieu tai khoan."}), 500
        if not any(str(a.get("username", "")).lower() == default_account["username"] for a in accounts):
            accounts.insert(0, default_account)

    matched = next(
        (
            account
            for account in accounts
            if str(account.get("username", "")).lower() == username.lower()
            and str(account.get("password", "")) == password
        ),
        None,
    )
    if not matched:
        return jsonify({"error": "Sai tên đăng nhập hoặc mật khẩu."}), 401

    return jsonify(
        {
            "ok": True,
            "user": {
                "role": role,
                "username": matched.get("username", username),
                "fullName": matched.get("fullName", ""),
                "schoolName": matched.get("schoolName", ""),
                "homeroomClass": matched.get("homeroomClass", ""),
                "examGrade": matched.get("examGrade", ""),
                "createdAt": matched.get("createdAt", ""),
            },
        }
    )


@app.route("/api/auth/register", methods=["POST", "OPTIONS"])
def auth_register():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    role = str(payload.get("role", "student")).strip().lower()
    full_name = str(payload.get("fullName", "")).strip() or "Hoc sinh"
    username = str(payload.get("username", "")).strip()
    password = str(payload.get("password", "")).strip()

    if role != "student":
        return jsonify({"error": "Chuc nang dang ky tai trang nay chi ap dung cho hoc sinh."}), 400
    if len(username) < 3:
        return jsonify({"error": "Ten dang nhap phai tu 3 ky tu tro len."}), 400
    if len(password) < 4:
        return jsonify({"error": "Mat khau phai tu 4 ky tu tro len."}), 400

    path = _hs_accounts_path()
    accounts: List[dict] = []
    if path.exists():
        try:
            accounts = _parse_hs_accounts_xlsx(path.read_bytes())
        except Exception:
            return jsonify({"error": "Khong doc duoc du lieu tai khoan hoc sinh."}), 500

    if not any(str(a.get("username", "")).lower() == "student" for a in accounts):
        accounts.insert(0, {"fullName": "Hoc sinh mac dinh", "username": "student", "password": "student", "createdAt": "", "sourceOrder": 0})

    if any(str(a.get("username", "")).lower() == username.lower() for a in accounts):
        return jsonify({"error": "Ten dang nhap da ton tai. Hay chon ten khac."}), 409

    accounts.append(
        {
            "fullName": full_name,
            "username": username,
            "password": password,
            "schoolName": "",
            "homeroomClass": "",
            "examGrade": "",
            "createdAt": datetime.now().isoformat(timespec="seconds"),
        }
    )
    raw = _build_accounts_workbook(accounts, "Accounts_HS")
    ok, result = _write_accounts_file(raw, [HS_ACCOUNTS_FILE, HS_ACCOUNTS_LEGACY_FILE])
    if not ok:
        return jsonify({"error": result}), 500

    return jsonify(
        {
            "ok": True,
            "fileName": result,
            "user": {"role": "student", "username": username, "fullName": full_name},
        }
    )


@app.route("/api/student-profile/update", methods=["POST", "OPTIONS"])
def update_student_profile():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    username = str(payload.get("username", "")).strip()
    school_name = str(payload.get("schoolName", "")).strip()
    homeroom_class = str(payload.get("homeroomClass", "")).strip()
    exam_grade = str(payload.get("examGrade", "")).strip()

    if not username:
        return jsonify({"error": "Thieu ten dang nhap hoc sinh."}), 400
    if not school_name or not homeroom_class or not exam_grade:
        return jsonify({"error": "Thieu thong tin truong, lop sinh hoat hoac lop kiem tra."}), 400

    path = _hs_accounts_path()
    accounts: List[dict] = []
    if path.exists():
        try:
            accounts = _parse_hs_accounts_xlsx(path.read_bytes())
        except Exception:
            return jsonify({"error": "Khong doc duoc du lieu tai khoan hoc sinh."}), 500

    updated = False
    for account in accounts:
        if str(account.get("username", "")).lower() == username.lower():
            account["schoolName"] = school_name
            account["homeroomClass"] = homeroom_class
            account["examGrade"] = exam_grade
            updated = True
            break

    if not updated:
        return jsonify({"error": "Khong tim thay tai khoan hoc sinh de cap nhat."}), 404

    raw = _build_accounts_workbook(accounts, "Accounts_HS")
    ok, result = _write_accounts_file(raw, [HS_ACCOUNTS_FILE, HS_ACCOUNTS_LEGACY_FILE])
    if not ok:
        return jsonify({"error": result}), 500

    return jsonify(
        {
            "ok": True,
            "fileName": result,
            "profile": {
                "username": username,
                "schoolName": school_name,
                "homeroomClass": homeroom_class,
                "examGrade": exam_grade,
            },
        }
    )


@app.get("/api/student-profile")
def get_student_profile():
    username = str(request.args.get("username", "")).strip()
    if not username:
        return jsonify({"error": "Thieu ten dang nhap hoc sinh."}), 400

    account = _get_student_account(username)
    if not account:
        return jsonify({"error": "Khong tim thay hoc sinh."}), 404

    return jsonify(
        {
            "ok": True,
            "profile": {
                "username": account.get("username", username),
                "fullName": account.get("fullName", ""),
                "schoolName": account.get("schoolName", ""),
                "homeroomClass": account.get("homeroomClass", ""),
                "examGrade": account.get("examGrade", ""),
                "createdAt": account.get("createdAt", ""),
            },
        }
    )


@app.route("/api/chat-gemini", methods=["POST", "OPTIONS"])
def chat_gemini():
    if request.method == "OPTIONS":
        return ("", 204)

    payload = request.get_json(silent=True) or {}
    message = str(payload.get("message", "")).strip()
    username = str(payload.get("username", "unknown")).strip() or "unknown"
    exam_id = str(payload.get("exam_id", "home")).strip() or "home"
    history = payload.get("history", [])
    if not isinstance(history, list):
        history = []
    history = history[-20:]
    if not message:
        return jsonify({"error": "Noi dung tin nhan dang rong."}), 400

    try:
        reply = _call_gemini(message, history)
        _append_chat_log(username, exam_id, message, reply, is_error=False)
        return jsonify({"ok": True, "reply": reply})
    except ValueError as exc:
        _append_chat_log(username, exam_id, message, str(exc), is_error=True)
        return jsonify({"error": str(exc)}), 400
    except Exception:
        _append_chat_log(username, exam_id, message, "Khong the tra loi tu Gemini luc nay.", is_error=True)
        return jsonify({"error": "Khong the tra loi tu Gemini luc nay."}), 500


@app.route("/api/submit-answer", methods=["POST", "OPTIONS"])
def submit_answer():
    if request.method == "OPTIONS":
        return ("", 204)

    logger.info(f"📤 REQUEST: POST /api/submit-answer")
    
    try:
        answer_text = request.form.get('answer', '').strip()
        exam_id = request.form.get('exam_id', '1')
        username = request.form.get('username', 'unknown').strip() or 'unknown'
        elapsed_time_mm_ss = request.form.get('elapsed_time_mm_ss', '').strip()
        
        logger.info(f"   👤 Username: {username}")
        logger.info(f"   📋 Exam ID: {exam_id}")
        logger.info(f"   ⏱️  Elapsed time: {elapsed_time_mm_ss or 'unknown'}")
        logger.info(f"   📝 Answer length: {len(answer_text)} characters")
        
        # Lấy dữ liệu tracking thời gian
        time_from_page_load_to_start = request.form.get('time_from_page_load_to_start', '0')
        time_from_start_to_submit = request.form.get('time_from_start_to_submit', '0')
        hint_timing = request.form.get('hint_timing', '{}')

        # Lưu trực tiếp theo cấu trúc trường/lớp/học sinh trong _by_school
        exam_dir = _submission_exam_dir(username, exam_id)
        exam_dir.mkdir(parents=True, exist_ok=True)

        # Lưu file trả lời
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        # Lưu văn bản trả lời
        if answer_text:
            answer_file = exam_dir / f"answer_{timestamp}.txt"
            answer_file.write_text(answer_text, encoding="utf-8")
            logger.debug(f"   ✓ Lưu file trả lời: {answer_file.name}")

        # Lưu các file được tải lên
        uploaded_files = []
        for key in request.files:
            file = request.files[key]
            if file and file.filename:
                # Sanitize filename
                filename = Path(file.filename).name
                file_path = exam_dir / f"{timestamp}_{filename}"
                file.save(str(file_path))
                uploaded_files.append(filename)
                logger.debug(f"   ✓ Lưu file tải lên: {filename}")
        
        logger.info(f"   📎 Files uploaded: {len(uploaded_files)}")
        
        # Lưu dữ liệu tracking thời gian (ghi rõ bằng tiếng Việt)
        try:
            hint_timing_obj = json.loads(hint_timing) if hint_timing else {}
        except (TypeError, json.JSONDecodeError):
            hint_timing_obj = {}

        hint_label_map = {
            "hint1": "Nút 1",
            "hint2": "Nút 2",
            "hint3": "Nút 3",
            "hint4": "Nút 4",
        }
        hint_timing_vn = {}
        for hint_key, hint_seconds in hint_timing_obj.items():
            hint_name = hint_label_map.get(hint_key, hint_key)
            hint_timing_vn[f"{hint_name} (giây sau khi bắt đầu làm bài)"] = hint_seconds

        if not elapsed_time_mm_ss:
            try:
                elapsed_seconds = max(0, int(float(time_from_start_to_submit)))
                elapsed_time_mm_ss = f"{elapsed_seconds // 60:02d}:{elapsed_seconds % 60:02d}"
            except (TypeError, ValueError):
                elapsed_time_mm_ss = "unknown"

        timing_data = {
            "ma_thoi_diem_luu": timestamp,
            "thoi_gian_tu_luc_tai_trang_den_luc_bat_dau_lam_bai_giay": float(time_from_page_load_to_start),
            "thoi_gian_tu_luc_bat_dau_lam_bai_den_luc_nop_bai_giay": float(time_from_start_to_submit),
            "thoi_diem_bam_cac_nut_goi_y_sau_khi_bat_dau_lam_bai_giay": hint_timing_vn,
            "thoi_gian_dem_toi_khi_nop_bai_mm_ss": elapsed_time_mm_ss,
            "so_luong_file_tai_len": len(uploaded_files),
            "danh_sach_ten_file_tai_len": uploaded_files
        }
        timing_file = exam_dir / f"timing_{timestamp}.json"
        with timing_file.open("w", encoding="utf-8") as f:
            json.dump(timing_data, f, indent=2, ensure_ascii=False)
        logger.debug(f"   ✓ Lưu timing data: {timing_file.name}")

        logger.info(f"✅ SUCCESS: Answer submitted by {username} for exam {exam_id}")
        
        return jsonify({
            "ok": True,
            "message": "Nộp bài thành công",
            "files_uploaded": len(uploaded_files)
        })

    except ValueError as e:
        logger.warning(f"⚠️ VALIDATION in submit_answer: {str(e)}")
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        logger.error(f"❌ ERROR in submit_answer: {type(e).__name__}: {str(e)}")
        import traceback
        logger.error(traceback.format_exc())
        return jsonify({"error": str(e)}), 500


@app.route("/api/submissions/rebuild-by-school", methods=["POST", "OPTIONS"])
def rebuild_submissions_by_school_api():
    if request.method == "OPTIONS":
        return ("", 204)

    try:
        ok_count, total = rebuild_submissions_by_school()
        output_dir = Path(__file__).parent / "submissions" / "_by_school"
        return jsonify(
            {
                "ok": True,
                "message": "Da gom submissions theo truong",
                "total_users": total,
                "synced_users": ok_count,
                "output_dir": str(output_dir),
            }
        )
    except Exception as exc:
        logger.error(f"Loi rebuild submissions theo truong: {exc}")
        return jsonify({"error": str(exc)}), 500


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
