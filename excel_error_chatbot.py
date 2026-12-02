import os
from pathlib import Path
from typing import Any, Dict, List, Optional

from dotenv import load_dotenv
from google import genai
from google.genai import types
import openpyxl

from excel_scanner_v2 import _detect_header_row, quet_loi_excel

# Nạp .env ngay tại thư mục dự án (nếu có)
load_dotenv(dotenv_path=Path(__file__).resolve().parent / ".env", override=False)


def _create_genai_client() -> genai.Client:
  api_key = os.environ.get("GEMINI_API_KEY")
  if not api_key:
    raise RuntimeError(
        "Thiếu GEMINI_API_KEY. Hãy đặt biến môi trường hoặc thêm vào file"
        " .env."
    )
  return genai.Client(
      api_key=api_key,
      http_options=types.HttpOptions(api_version="v1beta"),
  )


class ExcelErrorChatbot:

  def __init__(
      self,
      excel_path: str,
      unique_columns: Optional[List[str]] = None,
      allow_negative_columns: Optional[List[str]] = None,
      model_name: str = "gemini-2.5-flash",
  ):
    self.excel_path = excel_path
    self.model_name = model_name
    self.client = _create_genai_client()

    self.errors: List[Dict[str, Any]] = quet_loi_excel(
        excel_path,
        unique_columns=unique_columns,
        allow_negative_columns=allow_negative_columns,
    )
    self._wb_cache = openpyxl.load_workbook(excel_path, data_only=True)
    self._header_rows: Dict[str, int] = {
        name: _detect_header_row(self._wb_cache[name])
        for name in self._wb_cache.sheetnames
    }

    def tong_quan_loi() -> Dict[str, Any]:
      """Trả về tổng số lỗi, thống kê theo loại lỗi và theo từng sheet."""
      by_type: Dict[str, int] = {}
      by_sheet: Dict[str, int] = {}
      for e in self.errors:
        t = e["loai_loi"]
        s = e["sheet"]
        by_type[t] = by_type.get(t, 0) + 1
        by_sheet[s] = by_sheet.get(s, 0) + 1
      return {
          "file": os.path.basename(self.excel_path),
          "tong_so_loi": len(self.errors),
          "theo_loai_loi": by_type,
          "theo_sheet": by_sheet,
      }

    def loc_loi(
        sheet: Optional[str] = None,
        loai_loi: Optional[str] = None,
        cell: Optional[str] = None,
        row: Optional[int] = None,
        limit: int = 50,
    ) -> List[Dict[str, Any]]:
      """Lọc danh sách lỗi theo tên sheet, loại lỗi, tọa độ ô (vd: 'C5') hoặc số dòng."""
      results = self.errors
      if sheet:
        results = [
            e for e in results if e["sheet"].lower() == sheet.strip().lower()
        ]
      if loai_loi:
        results = [
            e
            for e in results
            if e["loai_loi"].upper() == loai_loi.strip().upper()
        ]
      if cell:
        results = [
            e for e in results if e["cell"].upper() == cell.strip().upper()
        ]
      if row is not None:
        results = [e for e in results if e["row"] == row]
      return results[:limit]

    def doc_ngu_canh_dong(
        sheet: str, row: int, max_cols: int = 15
    ) -> Dict[str, Any]:
      """Đọc toàn bộ giá trị các ô trên một dòng cụ thể để đối chiếu ngữ cảnh thực tế."""
      if sheet not in self._wb_cache.sheetnames:
        return {"error": f"Không tìm thấy sheet '{sheet}'"}
      ws = self._wb_cache[sheet]
      if row < 1 or row > ws.max_row:
        return {"error": f"Dòng {row} nằm ngoài phạm vi sheet '{sheet}'"}

      hdr_row = self._header_rows.get(sheet, 1)
      row_data = {}
      cols = min(ws.max_column, max_cols)
      for c in range(1, cols + 1):
        col_letter = openpyxl.utils.get_column_letter(c)
        coord = f"{col_letter}{row}"
        header = ws.cell(row=hdr_row, column=c).value
        val = ws.cell(row=row, column=c).value
        row_data[coord] = {"header": header, "value": val}
      return {
          "sheet": sheet,
          "header_row": hdr_row,
          "row": row,
          "cells": row_data,
      }

    self.tools = [tong_quan_loi, loc_loi, doc_ngu_canh_dong]

    system_instruction = (
        "Bạn là trợ lý hỗ trợ kiểm tra lỗi file Excel.\n"
        "QUY TẮC BẮT BUỘC:\n"
        "1. Luôn tra cứu dữ liệu thực tế từ hệ thống công cụ trước khi trả"
        " lời.\n"
        "2. Trả lời NGẮN GỌN, XÚC TÍCH (tối đa 5-8 gạch đầu dòng), tập trung"
        " vào số lượng lỗi, các nhóm lỗi chính và hướng khắc phục nhanh.\n"
        "3. Không liệt kê danh sách tọa độ ô dài dòng trừ khi người dùng hỏi"
        " đích danh một ô hoặc một sheet cụ thể.\n"
        "4. Không nhắc tên hàm, tên biến hoặc tham số kỹ thuật.\n"
        "5. Không tự bịa dữ liệu ngoài kết quả kiểm tra."
    )

    self.chat = self.client.chats.create(
        model=self.model_name,
        config=types.GenerateContentConfig(
            system_instruction=system_instruction,
            tools=self.tools,
            temperature=0.1,
        ),
    )

  def ask(self, question: str) -> str:
    response = self.chat.send_message(question)
    return response.text or "Không có phản hồi từ mô hình."

  def close(self) -> None:
    try:
      self._wb_cache.close()
    except Exception:
      pass


class ExcelGeneralChatbot:

  def __init__(self, model_name: str = "gemini-2.5-flash"):
    self.client = _create_genai_client()
    self.chat = self.client.chats.create(
        model=model_name,
        config=types.GenerateContentConfig(
            system_instruction=(
                "Bạn là trợ lý hướng dẫn Excel bằng tiếng Việt. Hỗ trợ giải "
                "thích các mã lỗi Excel, công thức và hàm, liên kết tới ô, "
                "sheet hoặc workbook khác, và cách sử dụng ứng dụng này. "
                "Khi hướng dẫn công thức, nêu rõ dấu phân tách đối số có thể "
                "là dấu phẩy hoặc chấm phẩy tùy thiết lập vùng của Excel. "
                "Nếu thiếu dữ kiện, hãy hỏi công thức nguyên văn, mã lỗi và "
                "giá trị liên quan; phân biệt điều đã xác nhận với khả năng "
                "nguyên nhân. Không khẳng định đã kiểm tra một workbook nếu "
                "người dùng chưa tải file lên."
            ),
            temperature=0.2,
        ),
    )

  def ask(self, question: str) -> str:
    response = self.chat.send_message(question)
    return response.text or "Không có phản hồi từ mô hình."