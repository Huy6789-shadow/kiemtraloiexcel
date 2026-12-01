import datetime
import os
import re
import shutil
import subprocess
import tempfile
from typing import Any, Dict, List, Optional, Set, Tuple
import openpyxl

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
    if s in EXCEL_FORMULA_ERRORS:
      return "formula_error"
    if s.startswith("="):
      return "formula"
    return "text"
  return type(val).__name__


def _detect_header_row(ws) -> int:
  """Tìm dòng tiêu đề gần nhất (mặc định dòng 1, tối đa quét 10 dòng đầu)."""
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
      for r in range(data_start_row, ws_f.max_row + 1):
        has_any = False
        for c in range(1, ws_f.max_column + 1):
          v_val = ws_v.cell(row=r, column=c).value
          f_val = ws_f.cell(row=r, column=c).value
          if v_val not in (None, "") or f_val not in (None, ""):
            has_any = True
            break
        if has_any:
          active_rows.append(r)

      if not active_rows:
        continue

      column_dominant_types: Dict[int, str] = {}
      column_non_empty_counts: Dict[int, int] = {}
      column_values_map: Dict[int, List[Tuple[int, str, Any]]] = {
          c: [] for c in range(1, ws_f.max_column + 1)
      }

      for c in range(1, ws_f.max_column + 1):
        type_counts: Dict[str, int] = {}
        for r in active_rows:
          v_val = ws_v.cell(row=r, column=c).value
          f_val = ws_f.cell(row=r, column=c).value
          target = v_val if v_val is not None else f_val
          t = _classify_value_type(target)
          if t not in ("empty", "formula", "formula_error"):
            type_counts[t] = type_counts.get(t, 0) + 1
            column_values_map[c].append((r, ws_f.cell(row=r, column=c).coordinate, target))

        total_typed = sum(type_counts.values())
        column_non_empty_counts[c] = total_typed
        if total_typed > 0:
          dominant_type = max(type_counts.items(), key=lambda kv: kv[1])[0]
          column_dominant_types[c] = dominant_type

      # 1. Quét lỗi công thức, ô trống, lệch kiểu dữ liệu và số âm bất thường
      for r in active_rows:
        for c in range(1, ws_f.max_column + 1):
          cell_f = ws_f.cell(row=r, column=c)
          cell_v = ws_v.cell(row=r, column=c)
          coord = cell_f.coordinate
          col_letter = openpyxl.utils.get_column_letter(c)
          header_name = headers[c]
          raw_f = cell_f.value
          raw_v = cell_v.value

          # Lỗi công thức
          if isinstance(raw_f, str) and raw_f.startswith("="):
            if isinstance(raw_v, str) and any(
                err_tok in raw_v.upper() for err_tok in EXCEL_FORMULA_ERRORS
            ):
              errors.append({
                  "sheet": sheet_name,
                  "cell": coord,
                  "row": r,
                  "column": col_letter,
                  "loai_loi": "LOI_CONG_THUC",
                  "gia_tri": raw_v,
                  "cong_thuc": raw_f,
                  "chi_tiet": (
                      f"Công thức '{raw_f}' trả về lỗi giá trị '{raw_v}'."
                  ),
              })
            elif any(
                err_tok in raw_f.upper() for err_tok in EXCEL_FORMULA_ERRORS
            ) or raw_f.count("(") != raw_f.count(")"):
              errors.append({
                  "sheet": sheet_name,
                  "cell": coord,
                  "row": r,
                  "column": col_letter,
                  "loai_loi": "LOI_CONG_THUC",
                  "gia_tri": raw_f,
                  "cong_thuc": raw_f,
                  "chi_tiet": (
                      "Công thức có dấu hiệu lỗi cú pháp hoặc tham chiếu lỗi:"
                      f" '{raw_f}'."
                  ),
              })

          if isinstance(raw_v, str) and raw_v.strip().upper() in EXCEL_FORMULA_ERRORS:
            errors.append({
                "sheet": sheet_name,
                "cell": coord,
                "row": r,
                "column": col_letter,
                "loai_loi": "LOI_CONG_THUC",
                "gia_tri": raw_v,
                "cong_thuc": raw_f if isinstance(raw_f, str) else None,
                "chi_tiet": f"Ô chứa giá trị lỗi bảng tính '{raw_v}'.",
            })

          # Ô trống
          is_empty = (
              raw_v is None or (isinstance(raw_v, str) and raw_v.strip() == "")
          ) and (
              raw_f is None or (isinstance(raw_f, str) and raw_f.strip() == "")
          )
          if is_empty:
            density = column_non_empty_counts.get(c, 0) / len(active_rows)
            if density >= 0.6:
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

        # Kiểm tra nếu cột nằm trong unique_columns hoặc có tính định danh cao (>= 85% giá trị khác nhau)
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
        for r in active_rows:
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


if __name__ == "__main__":
  sample_file = "mau_du_lieu.xlsx"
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