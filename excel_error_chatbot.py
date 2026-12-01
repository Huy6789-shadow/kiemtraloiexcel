import json
import os
from typing import Any, Dict, List, Optional
from excel_scanner_v2 import quet_loi_excel
from google import genai
from google.genai import types
import openpyxl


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
    self.client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

    # Quét lỗi một lần khi nạp file
    self.errors: List[Dict[str, Any]] = quet_loi_excel(
        excel_path,
        unique_columns=unique_columns,
        allow_negative_columns=allow_negative_columns,
    )
    self._wb_cache = openpyxl.load_workbook(excel_path, data_only=True)

    # ---- Khai báo các Tool cho LLM ----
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

      row_data = {}
      cols = min(ws.max_column, max_cols)
      for c in range(1, cols + 1):
        col_letter = openpyxl.utils.get_column_letter(c)
        coord = f"{col_letter}{row}"
        header = ws.cell(row=1, column=c).value
        val = ws.cell(row=row, column=c).value
        row_data[coord] = {"header": header, "value": val}
      return {"sheet": sheet, "row": row, "cells": row_data}

    self.tools = [tong_quan_loi, loc_loi, doc_ngu_canh_dong]

    system_instruction = (
        "Bạn là trợ lý kỹ thuật kiểm tra lỗi file Excel.\n"
        "QUY TẮC BẮT BUỘC:\n"
        "1. Luôn gọi tool (`tong_quan_loi`, `loc_loi`, `doc_ngu_canh_dong`) để"
        " lấy dữ liệu thật trước khi trả lời.\n"
        "2. Mọi nhận định về lỗi PHẢI trích dẫn chính xác `sheet`, `cell`"
        " (tọa độ ô), `loai_loi` và `chi_tiet` từ kết quả tool.\n"
        "3. Không tự bịa thêm tọa độ ô, giá trị ô hoặc loại lỗi không có"
        " trong tool output.\n"
        "4. Trả lời rõ ràng, ngắn gọn, có cấu trúc bằng tiếng Việt."
    )

    # Khởi tạo phiên chat có giữ lịch sử hội thoại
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


if __name__ == "__main__":
  bot = ExcelErrorChatbot(
      excel_path="mau_du_lieu.xlsx",
      unique_columns=["Mã hồ sơ", "Mã thiết bị"],
      allow_negative_columns=["Chênh lệch"],
  )

  print(
      "Đã quét xong file. Nhập câu hỏi về lỗi Excel (gõ 'exit' để thoát):"
  )
  while True:
    user_q = input("\nBạn: ").strip()
    if not user_q:
      continue
    if user_q.lower() in ("exit", "quit"):
      break
    print(f"\nBot: {bot.ask(user_q)}")