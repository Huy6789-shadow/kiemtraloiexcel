from copy import copy
import datetime
import os
import re
import shutil
import subprocess
import tempfile
from typing import Any, Dict, List, Optional, Set, Tuple
import openpyxl
from openpyxl.styles import PatternFill

EXCEL_FORMULA_ERRORS = {
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
    "#SPILL!",
    "#CALC!",
}

START_DATE_KEYWORDS = (
    "từ ngày",
    "tu ngay",
    "bắt đầu",
    "bat dau",
    "ngày bắt đầu",
    "ngay bat dau",
    "start",
    "from",
)
END_DATE_KEYWORDS = (
    "đến ngày",
    "den ngay",
    "kết thúc",
    "ket thuc",
    "ngày kết thúc",
    "ngay ket thuc",
    "end",
    "to",
)
ALLOW_NEGATIVE_KEYWORDS = (
    "chênh lệch",
    "chenh lech",
    "lãi",
    "lai",
    "lỗ",
    "lo",
    "biến động",
    "bien dong",
    "delta",
    "balance",
)

SECTION_LABEL_PATTERN = re.compile(
    r"^(?:[IVX]+\s*/?\s*|[A-Z]\s*[\./\)]\s*|\d+(?:\.\d+)*\s*[\./\)]\s*)$",
    re.IGNORECASE,
)


def _convert_via_libreoffice(src_path: str, out_dir: str) -> Optional[str]:
  """Ép tính toán lại công thức bằng LibreOffice nếu có sẵn trên hệ thống."""
  soffice = shutil.which("soffice") or shutil.which("libreoffice")
  if not soffice:
    return None

  try:
    subprocess.run(
        [
            soffice,
            "--headless",
            "--convert-to",
            "xlsx",
            "--outdir",
            out_dir,
            src_path,
        ],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        timeout=60,
    )
    converted = os.path.join(out_dir, os.path.basename(src_path))
    return converted if os.path.exists(converted) else None
  except Exception:
    return None


def _normalize_date(val: Any) -> Optional[datetime.date]:
  """Chuyển giá trị ngày/datetime về datetime.date để so sánh đồng nhất."""
  if isinstance(val, datetime.datetime):
    return val.date()
  if isinstance(val, datetime.date):
    return val
  return None


def _classify_value_type(val: Any) -> str:
  """Phân loại kiểu dữ liệu thực tế của ô."""
  if val is None or (isinstance(val, str) and val.strip() == ""):
    return "empty"
  if isinstance(val, bool):
    return "bool"
  if isinstance(val, (int, float)):
    return "number"
  if isinstance(val, (datetime.datetime, datetime.date)):
    return "date"
  if isinstance(val, str):
    s = val.strip()
    if any(tok in s.upper() for tok in EXCEL_FORMULA_ERRORS):
      return "formula_error"
    if s.startswith("="):
      return "formula"
    return "text"
  return type(val).__name__


def _detect_header_row(ws) -> int:
  """Tìm dòng tiêu đề cột (mặc định dòng 1, tối đa quét 10 dòng đầu)."""
  best_row = 1
  best_non_empty = 0
  for r in range(1, min(ws.max_row, 10) + 1):
    non_empty = sum(
        1
        for c in range(1, ws.max_column + 1)
        if ws.cell(row=r, column=c).value not in (None, "")
    )
    if non_empty > best_non_empty:
      best_non_empty = non_empty
      best_row = r
  return best_row


def _is_column_index_row(ws_v, ws_f, row_idx: int) -> bool:
  """Nhận diện dòng đánh số thứ tự cột (ví dụ: 1, 2, 3, 4...)."""
  nums: List[int] = []
  non_empty_count = 0
  for c in range(1, ws_f.max_column + 1):
    val = ws_v.cell(row=row_idx, column=c).value
    if val is None or (isinstance(val, str) and val.strip() == ""):
      continue
    non_empty_count += 1
    if isinstance(val, (int, float)) and not isinstance(val, bool):
      if float(val).is_integer() and 1 <= int(val) <= 200:
        nums.append(int(val))
    elif isinstance(val, str) and val.strip().isdigit():
      n = int(val.strip())
      if 1 <= n <= 200:
        nums.append(n)

  if non_empty_count < 3 or len(nums) < 3:
    return False
  increasing = sum(1 for i in range(1, len(nums)) if nums[i] > nums[i - 1])
  return (len(nums) / non_empty_count) >= 0.75 and increasing >= len(nums) - 2


def _is_section_header_row(ws_v, ws_f, row_idx: int) -> bool:
  """Nhận diện dòng tiêu đề phần/mục (như I/, II/, A. Công tác..., mục nhóm)."""
  non_empty_cells: List[Tuple[int, Any]] = []
  for c in range(1, ws_f.max_column + 1):
    v_val = ws_v.cell(row=row_idx, column=c).value
    f_val = ws_f.cell(row=row_idx, column=c).value
    target = v_val if v_val not in (None, "") else f_val
    if target not in (None, ""):
      non_empty_cells.append((c, target))

  if not non_empty_cells:
    return False

  has_numeric_payload = False
  text_parts: List[str] = []
  for _, val in non_empty_cells:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
      has_numeric_payload = True
    elif isinstance(val, str):
      s = val.strip()
      if s.startswith("="):
        if any(fn in s.upper() for fn in ("SUM", "SUBTOTAL", "VLOOKUP", "IF")):
          has_numeric_payload = True
      else:
        text_parts.append(s)

  if has_numeric_payload:
    return False

  if len(non_empty_cells) <= 2 and len(text_parts) >= 1:
    joined = " ".join(text_parts).strip()
    if SECTION_LABEL_PATTERN.match(joined) or len(joined) <= 120:
      return True

  return False


def _find_formula_error(raw_f: Any, raw_v: Any) -> Optional[Tuple[str, str]]:
  """Kiểm tra lỗi công thức thực sự; bỏ qua các biểu thức '+' hoặc chuỗi diễn giải hợp lệ."""
  if isinstance(raw_v, str):
    v_upper = raw_v.strip().upper()
    for err_tok in EXCEL_FORMULA_ERRORS:
      if err_tok in v_upper:
        return (
            raw_v.strip(),
            f"Ô có giá trị lỗi bảng tính '{raw_v.strip()}'.",
        )

  if isinstance(raw_f, str):
    s = raw_f.strip()
    is_formula_like = s.startswith("=") or (
        s.startswith("+")
        and len(s) > 1
        and not s[1:].replace(".", "", 1).isdigit()
    )
    if is_formula_like:
      s_upper = s.upper()
      for err_tok in EXCEL_FORMULA_ERRORS:
        if err_tok in s_upper:
          return (
              s,
              f"Công thức chứa tham chiếu lỗi '{err_tok}': '{s}'.",
          )

      if s.count("(") != s.count(")"):
        return (
            s,
            f"Công thức mất cân bằng dấu ngoặc: '{s}'.",
        )

      if re.search(r"[\+\-\*/&]\s*$", s):
        return (
            s,
            f"Công thức kết thúc dang dở thiếu toán hạng: '{s}'.",
        )

  return None


def _check_broken_links(
    ws_f,
    ws_v,
    sheet_name: str,
    row_idx: int,
    col_idx: int,
    existing_sheets: Set[str],
) -> Optional[Dict[str, Any]]:
  """Tìm các liên kết/tham chiếu đang bị sai hoặc hỏng trên một ô."""
  cell_f = ws_f.cell(row=row_idx, column=col_idx)
  cell_v = ws_v.cell(row=row_idx, column=col_idx)
  coord = cell_f.coordinate
  col_letter = openpyxl.utils.get_column_letter(col_idx)
  raw_f = cell_f.value
  raw_v = cell_v.value

  # 1. Tham chiếu hỏng #REF! nằm trực tiếp trong công thức hoặc chuỗi giá trị
  if (isinstance(raw_f, str) and "#REF!" in raw_f.upper()) or (
      isinstance(raw_v, str)
      and "#REF!" in raw_v.upper()
      and not (isinstance(raw_f, str) and raw_f.strip().startswith("="))
  ):
    return {
        "sheet": sheet_name,
        "cell": coord,
        "row": row_idx,
        "column": col_letter,
        "loai_loi": "LIEN_KET_SAI",
        "gia_tri": (
            raw_f
            if isinstance(raw_f, str) and "#REF!" in raw_f.upper()
            else raw_v
        ),
        "cong_thuc": raw_f if isinstance(raw_f, str) else None,
        "chi_tiet": (
            f"Liên kết/tham chiếu bị hỏng (#REF!) tại ô {coord}:"
            f" {raw_f or raw_v!r}."
        ),
    }

  # 2. Liên kết tới trang tính nội bộ không tồn tại hoặc dư khoảng trắng tên sheet
  if isinstance(raw_f, str) and ("=" in raw_f or raw_f.strip().startswith("+")):
    for match in re.finditer(
        r"(?:'([^']+)'|([A-Za-z0-9_\u00C0-\u1EF9 ]+?))!", raw_f
    ):
      raw_ref_sheet = (
          match.group(1) if match.group(1) is not None else (match.group(2) or "")
      )
      if not raw_ref_sheet:
        continue
      prefix = raw_f[: match.start()]
      if prefix.endswith("["):
        continue

      stripped_ref = raw_ref_sheet.strip()
      if raw_ref_sheet not in existing_sheets:
        if stripped_ref in existing_sheets:
          return {
              "sheet": sheet_name,
              "cell": coord,
              "row": row_idx,
              "column": col_letter,
              "loai_loi": "LIEN_KET_SAI",
              "gia_tri": raw_v,
              "cong_thuc": raw_f,
              "chi_tiet": (
                  f"Tên trang tính '{raw_ref_sheet!r}' dư khoảng trắng/lệch"
                  f" tên chuẩn '{stripped_ref}' trong công thức: {raw_f!r}."
              ),
          }
        return {
            "sheet": sheet_name,
            "cell": coord,
            "row": row_idx,
            "column": col_letter,
            "loai_loi": "LIEN_KET_SAI",
            "gia_tri": raw_v,
            "cong_thuc": raw_f,
            "chi_tiet": (
                f"Liên kết trỏ tới trang tính không tồn tại '{stripped_ref}'"
                f" trong công thức: {raw_f!r}."
            ),
        }

  # 3. Hyperlink hỏng hoặc thiếu đích
  if cell_f.hyperlink is not None:
    target = (
        cell_f.hyperlink.target or cell_f.hyperlink.location or ""
    ).strip()
    if not target:
      return {
          "sheet": sheet_name,
          "cell": coord,
          "row": row_idx,
          "column": col_letter,
          "loai_loi": "LIEN_KET_SAI",
          "gia_tri": raw_v,
          "cong_thuc": raw_f if isinstance(raw_f, str) else None,
          "chi_tiet": (
              f"Ô {coord} có siêu liên kết nhưng thiếu địa chỉ đích."
          ),
      }

  return None


def _find_date_pairs(headers: Dict[int, str]) -> List[Tuple[int, int, str, str]]:
  """Tìm các cặp cột (start_col, end_col, start_name, end_name) trong bảng."""
  start_cols: List[Tuple[int, str]] = []
  end_cols: List[Tuple[int, str]] = []

  for col_idx, name in headers.items():
    lower_name = name.strip().lower()
    if any(k in lower_name for k in START_DATE_KEYWORDS):
      start_cols.append((col_idx, name))
    elif any(k in lower_name for k in END_DATE_KEYWORDS):
      end_cols.append((col_idx, name))

  pairs: List[Tuple[int, int, str, str]] = []
  used_end_cols: Set[int] = set()

  for s_col, s_name in start_cols:
    best_match = None
    for e_col, e_name in end_cols:
      if e_col in used_end_cols or e_col <= s_col:
        continue
      best_match = (e_col, e_name)
      break
    if best_match:
      used_end_cols.add(best_match[0])
      pairs.append((s_col, best_match[0], s_name, best_match[1]))

  return pairs


def quet_loi_excel(
    file_path: str,
    unique_columns: Optional[List[str]] = None,
    allow_negative_columns: Optional[List[str]] = None,
    empty_density_threshold: float = 0.88,
) -> List[Dict[str, Any]]:
  """Quét toàn bộ sheet trong file .xlsx và trả về danh sách lỗi có tọa độ ô."""
  if not os.path.exists(file_path):
    raise FileNotFoundError(f"Không tìm thấy file: {file_path}")

  unique_set = {c.strip().lower() for c in (unique_columns or [])}
  allow_neg_set = {c.strip().lower() for c in (allow_negative_columns or [])}
  errors: List[Dict[str, Any]] = []

  with tempfile.TemporaryDirectory() as tmp_dir:
    calc_path = _convert_via_libreoffice(file_path, tmp_dir) or file_path

    wb_formula = openpyxl.load_workbook(file_path, data_only=False)
    wb_values = openpyxl.load_workbook(calc_path, data_only=True)
    existing_sheets: Set[str] = set(wb_formula.sheetnames)

    for sheet_name in wb_formula.sheetnames:
      ws_f = wb_formula[sheet_name]
      ws_v = wb_values[sheet_name]

      if ws_f.max_row == 0 or ws_f.max_column == 0:
        continue

      header_row = _detect_header_row(ws_f)
      data_start_row = header_row + 1

      headers: Dict[int, str] = {}
      for c in range(1, ws_f.max_column + 1):
        h_val = ws_f.cell(row=header_row, column=c).value
        headers[c] = str(h_val).strip() if h_val is not None else f"Cột {c}"

      active_rows: List[int] = []
      checkable_data_rows: Set[int] = set()

      for r in range(data_start_row, ws_f.max_row + 1):
        has_any = False
        for c in range(1, ws_f.max_column + 1):
          v_val = ws_v.cell(row=r, column=c).value
          f_val = ws_f.cell(row=r, column=c).value
          if v_val not in (None, "") or f_val not in (None, ""):
            has_any = True
            break
        if not has_any:
          continue

        active_rows.append(r)

        if not _is_column_index_row(ws_v, ws_f, r) and not _is_section_header_row(
            ws_v, ws_f, r
        ):
          checkable_data_rows.add(r)

      if not active_rows:
        continue

      column_dominant_types: Dict[int, str] = {}
      column_non_empty_counts: Dict[int, int] = {}
      column_values_map: Dict[int, List[Tuple[int, str, Any]]] = {
          c: [] for c in range(1, ws_f.max_column + 1)
      }

      for c in range(1, ws_f.max_column + 1):
        type_counts: Dict[str, int] = {}
        for r in checkable_data_rows:
          v_val = ws_v.cell(row=r, column=c).value
          f_val = ws_f.cell(row=r, column=c).value
          target = v_val if v_val is not None else f_val
          t = _classify_value_type(target)
          if t not in ("empty", "formula", "formula_error"):
            type_counts[t] = type_counts.get(t, 0) + 1
            column_values_map[c].append(
                (r, ws_f.cell(row=r, column=c).coordinate, target)
            )

        total_typed = sum(type_counts.values())
        column_non_empty_counts[c] = total_typed
        if total_typed > 0:
          dominant_type = max(type_counts.items(), key=lambda kv: kv[1])[0]
          column_dominant_types[c] = dominant_type

      # 1. Quét liên kết sai, lỗi công thức, ô trống, lệch kiểu và số âm
      for r in active_rows:
        is_checkable_row = r in checkable_data_rows

        for c in range(1, ws_f.max_column + 1):
          cell_f = ws_f.cell(row=r, column=c)
          cell_v = ws_v.cell(row=r, column=c)
          coord = cell_f.coordinate
          col_letter = openpyxl.utils.get_column_letter(c)
          header_name = headers[c]
          raw_f = cell_f.value
          raw_v = cell_v.value

          link_err = _check_broken_links(
              ws_f, ws_v, sheet_name, r, c, existing_sheets
          )
          if link_err is not None:
            errors.append(link_err)
          else:
            formula_err = _find_formula_error(raw_f, raw_v)
            if formula_err is not None:
              err_val, err_detail = formula_err
              errors.append({
                  "sheet": sheet_name,
                  "cell": coord,
                  "row": r,
                  "column": col_letter,
                  "loai_loi": "LOI_CONG_THUC",
                  "gia_tri": err_val,
                  "cong_thuc": raw_f if isinstance(raw_f, str) else None,
                  "chi_tiet": err_detail,
              })

          if not is_checkable_row:
            continue

          # Ô trống
          is_empty = (
              raw_v is None or (isinstance(raw_v, str) and raw_v.strip() == "")
          ) and (
              raw_f is None or (isinstance(raw_f, str) and raw_f.strip() == "")
          )
          if is_empty:
            denom = max(len(checkable_data_rows), 1)
            density = column_non_empty_counts.get(c, 0) / denom
            if density >= empty_density_threshold:
              errors.append({
                  "sheet": sheet_name,
                  "cell": coord,
                  "row": r,
                  "column": col_letter,
                  "loai_loi": "O_TRONG",
                  "gia_tri": None,
                  "cong_thuc": None,
                  "chi_tiet": (
                      f"Thiếu dữ liệu tại cột '{header_name}' (mật độ điền"
                      f" của cột là {density:.0%})."
                  ),
              })
            continue

          # Lệch kiểu dữ liệu
          expected_type = column_dominant_types.get(c)
          actual_target = raw_v if raw_v is not None else raw_f
          actual_type = _classify_value_type(actual_target)

          if (
              expected_type
              and actual_type not in ("empty", "formula", "formula_error")
              and actual_type != expected_type
          ):
            if expected_type == "number" and actual_type == "text":
              cleaned = re.sub(r"[,_\s]", "", str(actual_target))
              try:
                float(cleaned)
                errors.append({
                    "sheet": sheet_name,
                    "cell": coord,
                    "row": r,
                    "column": col_letter,
                    "loai_loi": "LECH_KIEU_DU_LIEU",
                    "gia_tri": actual_target,
                    "cong_thuc": (
                        raw_f
                        if isinstance(raw_f, str) and raw_f.startswith("=")
                        else None
                    ),
                    "chi_tiet": (
                        f"Giá trị số '{actual_target}' đang lưu dạng text thay"
                        " vì kiểu 'number'."
                    ),
                })
                continue
              except ValueError:
                pass

            errors.append({
                "sheet": sheet_name,
                "cell": coord,
                "row": r,
                "column": col_letter,
                "loai_loi": "LECH_KIEU_DU_LIEU",
                "gia_tri": actual_target,
                "cong_thuc": (
                    raw_f
                    if isinstance(raw_f, str) and raw_f.startswith("=")
                    else None
                ),
                "chi_tiet": (
                    f"Cột '{header_name}' chủ yếu là '{expected_type}', nhưng"
                    f" ô này có kiểu '{actual_type}' (giá trị:"
                    f" {actual_target!r})."
                ),
            })

          # Số âm bất thường
          if isinstance(actual_target, (int, float)) and not isinstance(
              actual_target, bool
          ):
            lower_header = header_name.lower()
            is_allowed_neg = lower_header in allow_neg_set or any(
                k in lower_header for k in ALLOW_NEGATIVE_KEYWORDS
            )
            if actual_target < 0 and not is_allowed_neg:
              errors.append({
                  "sheet": sheet_name,
                  "cell": coord,
                  "row": r,
                  "column": col_letter,
                  "loai_loi": "SO_AM_BAT_THUONG",
                  "gia_tri": actual_target,
                  "cong_thuc": (
                      raw_f
                      if isinstance(raw_f, str) and raw_f.startswith("=")
                      else None
                  ),
                  "chi_tiet": (
                      f"Giá trị âm ({actual_target}) xuất hiện tại cột"
                      f" '{header_name}'."
                  ),
              })

      # 2. Quét trùng dữ liệu theo cột
      for c, entries in column_values_map.items():
        if len(entries) < 2:
          continue
        header_name = headers[c]
        lower_header = header_name.lower()
        distinct_vals = {str(v).strip().lower() for _, _, v in entries}
        distinct_ratio = len(distinct_vals) / len(entries)

        should_check_unique = (lower_header in unique_set) or (
            distinct_ratio >= 0.85 and len(entries) >= 3
        )
        if not should_check_unique:
          continue

        seen_first_coord: Dict[str, str] = {}
        for r, coord, val in entries:
          norm_key = str(val).strip().lower()
          if norm_key in seen_first_coord:
            errors.append({
                "sheet": sheet_name,
                "cell": coord,
                "row": r,
                "column": openpyxl.utils.get_column_letter(c),
                "loai_loi": "TRUNG_DU_LIEU",
                "gia_tri": val,
                "cong_thuc": None,
                "chi_tiet": (
                    f"Giá trị {val!r} bị trùng tại cột '{header_name}' (lần"
                    f" đầu xuất hiện tại {seen_first_coord[norm_key]})."
                ),
            })
          else:
            seen_first_coord[norm_key] = coord

      # 3. Quét ngày bắt đầu lớn hơn ngày kết thúc
      date_pairs = _find_date_pairs(headers)
      for s_col, e_col, s_name, e_name in date_pairs:
        for r in checkable_data_rows:
          s_raw = ws_v.cell(row=r, column=s_col).value
          e_raw = ws_v.cell(row=r, column=e_col).value
          s_date = _normalize_date(s_raw)
          e_date = _normalize_date(e_raw)

          if s_date and e_date and s_date > e_date:
            s_coord = ws_f.cell(row=r, column=s_col).coordinate
            e_coord = ws_f.cell(row=r, column=e_col).coordinate
            errors.append({
                "sheet": sheet_name,
                "cell": s_coord,
                "row": r,
                "column": openpyxl.utils.get_column_letter(s_col),
                "loai_loi": "NGAY_BAT_DAU_LON_HON_NGAY_KET_THUC",
                "gia_tri": f"{s_date.isoformat()} > {e_date.isoformat()}",
                "cong_thuc": None,
                "chi_tiet": (
                    f"Ngày bắt đầu ({s_coord} - '{s_name}':"
                    f" {s_date.isoformat()}) lớn hơn ngày kết thúc ({e_coord}"
                    f" - '{e_name}': {e_date.isoformat()})."
                ),
            })

  return errors


def _goi_y_chinh_sua(err: Dict[str, Any]) -> str:
  """Sinh hướng dẫn chỉnh sửa cụ thể theo từng loại lỗi."""
  err_type = err.get("loai_loi", "")
  cell = err.get("cell", "")
  sheet = err.get("sheet", "")
  detail = str(err.get("chi_tiet", ""))

  if err_type == "LIEN_KET_SAI":
    if "#REF!" in detail.upper():
      return (
          f"Kiểm tra lại tham chiếu tại {sheet}!{cell} do vùng/ô nguồn bị xóa"
          " hoặc đổi cấu trúc; cập nhật lại đúng địa chỉ ô/vùng tham chiếu."
      )
    if (
        "dư khoảng trắng" in detail.lower()
        or "lệch tên chuẩn" in detail.lower()
    ):
      return (
          f"Chuẩn hóa lại tên trang tính trong công thức tại {sheet}!{cell} cho"
          " khớp chính xác tên sheet thật (bỏ dấu cách thừa nếu có)."
      )
    return (
        f"Kiểm tra lại liên kết/trang tính đích trong công thức hoặc hyperlink"
        f" tại {sheet}!{cell}."
    )

  if err_type == "LOI_CONG_THUC":
    return (
        f"Sửa công thức hoặc giá trị lỗi tại {sheet}!{cell} (kiểm tra ngoặc,"
        " toán tử, chia cho 0 hoặc ô nguồn đang lỗi)."
    )

  if err_type == "LECH_KIEU_DU_LIEU":
    return (
        f"Chuyển giá trị tại {sheet}!{cell} về đúng kiểu dữ liệu chủ đạo của"
        " cột (ví dụ chuyển chuỗi số sang dạng số)."
    )

  if err_type == "O_TRONG":
    return (
        f"Bổ sung dữ liệu còn thiếu tại {sheet}!{cell} (hoặc xác nhận nếu dòng"
        " này không áp dụng giá trị)."
    )

  if err_type == "SO_AM_BAT_THUONG":
    return (
        f"Kiểm tra lại dấu âm tại {sheet}!{cell}; sửa thành số dương nếu nhập"
        " nhầm hoặc xác nhận nếu đây là khoản giảm trừ hợp lệ."
    )

  if err_type == "TRUNG_DU_LIEU":
    return (
        f"Kiểm tra bản ghi trùng tại {sheet}!{cell}; xóa dòng trùng hoặc đổi"
        " mã định danh để đảm bảo duy nhất."
    )

  if err_type == "NGAY_BAT_DAU_LON_HON_NGAY_KET_THUC":
    return (
        f"Kiểm tra lại mốc thời gian tại {sheet}!{cell}; đảm bảo Ngày bắt đầu"
        " <= Ngày kết thúc."
    )

  return f"Kiểm tra và chỉnh sửa dữ liệu tại {sheet}!{cell}."


def xuat_file_excel_to_do(
    src_path: str,
    errors: List[Dict[str, Any]],
    output_path: str,
) -> str:
  """Tạo bản sao file Excel chỉ tô màu các ô lỗi (không gắn comment) và ghi chi tiết chỉnh sửa."""
  wb = openpyxl.load_workbook(src_path)
  red_fill = PatternFill(
      start_color="FCA5A5", end_color="FCA5A5", fill_type="solid"
  )

  # 1. Chỉ tô màu các ô lỗi (không tạo comment)
  for err in errors:
    s_name = err.get("sheet")
    coord = err.get("cell")
    if not s_name or not coord or s_name not in wb.sheetnames:
      continue
    ws = wb[s_name]
    cell = ws[coord]
    if not isinstance(cell, openpyxl.cell.cell.MergedCell):
      cell.fill = copy(red_fill)

  # 2. Ghi toàn bộ chi tiết lỗi và hướng dẫn chỉnh sửa vào sheet Danh_Sach_Loi
  summary_title = "Danh_Sach_Loi"
  if summary_title in wb.sheetnames:
    del wb[summary_title]
  ws_sum = wb.create_sheet(title=summary_title)
  ws_sum.append([
      "Sheet",
      "Ô",
      "Dòng",
      "Loại lỗi",
      "Giá trị hiện tại",
      "Chi tiết lỗi",
      "Hướng dẫn chỉnh sửa",
  ])

  for err in errors:
    ws_sum.append([
        err.get("sheet", ""),
        err.get("cell", ""),
        err.get("row", ""),
        err.get("loai_loi", ""),
        err.get("gia_tri", ""),
        err.get("chi_tiet", ""),
        _goi_y_chinh_sua(err),
    ])

  wb.save(output_path)
  return output_path


def _try_parse_number(val: Any) -> Optional[int | float]:
  """Chuyển chuỗi số sang int/float nếu hợp lệ; không áp dụng cho ô trống."""
  if val is None or isinstance(val, bool):
    return None
  if isinstance(val, (int, float)):
    return val
  if isinstance(val, str):
    cleaned = val.strip().replace(" ", "")
    if not cleaned:
      return None
    if re.fullmatch(r"[+-]?\d+(?:[.,]\d+)?", cleaned):
      try:
        num = float(cleaned.replace(",", "."))
        return int(num) if num.is_integer() else num
      except ValueError:
        return None
  return None


def _try_fix_formula_parentheses(formula: str) -> Optional[str]:
  """Tự đóng ngoặc nếu công thức chỉ thiếu dấu ')' ở cuối."""
  s = formula.strip()
  open_cnt = s.count("(")
  close_cnt = s.count(")")
  if open_cnt > close_cnt and not re.search(r"[\+\-\*/&=(]\s*$", s):
    return s + (")" * (open_cnt - close_cnt))
  return None


def xuat_file_excel_auto_fix(
    src_path: str,
    errors: List[Dict[str, Any]],
    output_path: str,
) -> str:
  """Tạo bản sao Excel tự sửa các lỗi an toàn (bỏ qua ô trống và liên kết sai) và ghi nhật ký sửa."""
  wb = openpyxl.load_workbook(src_path)
  fixed_fill = PatternFill(
      start_color="BBF7D0", end_color="BBF7D0", fill_type="solid"
  )
  fix_logs: List[List[Any]] = []

  for err in errors:
    err_type = err.get("loai_loi")
    # Ô trống và liên kết sai luôn bỏ qua khi tự sửa, không tự điền/đổi liên kết
    if err_type in ("O_TRONG", "LIEN_KET_SAI"):
      continue

    s_name = err.get("sheet")
    coord = err.get("cell")
    if not s_name or not coord or s_name not in wb.sheetnames:
      continue

    ws = wb[s_name]
    cell = ws[coord]
    if isinstance(cell, openpyxl.cell.cell.MergedCell):
      continue

    old_val = cell.value
    new_val = old_val
    action_note = ""

    if err_type == "LOI_CONG_THUC" and isinstance(old_val, str):
      fixed_f = _try_fix_formula_parentheses(old_val)
      if fixed_f and fixed_f != old_val:
        new_val = fixed_f
        action_note = "Tự bổ sung dấu ngoặc đóng cho công thức"

    elif err_type == "LECH_KIEU_DU_LIEU":
      parsed_num = _try_parse_number(old_val)
      if parsed_num is not None and str(parsed_num) != str(old_val).strip():
        new_val = parsed_num
        action_note = "Chuyển giá trị số lưu dạng chữ sang kiểu số"

    if new_val != old_val and action_note:
      cell.value = new_val
      cell.fill = copy(fixed_fill)
      fix_logs.append([
          s_name,
          coord,
          err.get("row", ""),
          err_type,
          action_note,
          repr(old_val),
          repr(new_val),
      ])

  log_sheet_name = "Nhat_Ky_Tu_Sua"
  if log_sheet_name in wb.sheetnames:
    del wb[log_sheet_name]
  ws_log = wb.create_sheet(title=log_sheet_name)
  ws_log.append([
      "Sheet",
      "Ô",
      "Dòng",
      "Loại lỗi",
      "Thao tác tự sửa",
      "Giá trị cũ",
      "Giá trị mới",
  ])
  for row_log in fix_logs:
    ws_log.append(row_log)

  wb.save(output_path)
  return output_path


if __name__ == "__main__":
  sample_file = "mau_kiem_tra_loi.xlsx"
  ds_loi = quet_loi_excel(
      sample_file,
      unique_columns=["Mã hồ sơ", "Mã thiết bị"],
      allow_negative_columns=["Chênh lệch"],
  )
  print(f"Tổng số lỗi: {len(ds_loi)}")
  for err in ds_loi:
    print(
        f"[{err['sheet']}!{err['cell']}] ({err['loai_loi']}) ->"
        f" {err['chi_tiet']}"
    )