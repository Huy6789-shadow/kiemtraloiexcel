import os
from pathlib import Path
import tempfile
from typing import Dict, List, Optional

from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from pydantic import BaseModel

from excel_error_chatbot import ExcelErrorChatbot

load_dotenv(dotenv_path=Path(__file__).resolve().parent / ".env", override=False)

app = FastAPI(title="Excel Error Chatbot API")
SESSIONS: Dict[str, ExcelErrorChatbot] = {}


class ChatRequest(BaseModel):
  session_id: str
  question: str


def _parse_csv(raw: Optional[str]) -> List[str]:
  if not raw:
    return []
  return [item.strip() for item in raw.split(",") if item.strip()]


@app.get("/")
def root():
  return {"status": "ok", "message": "Excel Error Chatbot API đang chạy."}


@app.post("/upload")
async def upload_excel(
    file: UploadFile = File(...),
    unique_columns: Optional[str] = Form(default=""),
    allow_negative_columns: Optional[str] = Form(default="Chênh lệch"),
):
  if not file.filename or not file.filename.lower().endswith(".xlsx"):
    raise HTTPException(
        status_code=400, detail="Chỉ hỗ trợ file .xlsx hiện tại."
    )

  with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
    content = await file.read()
    tmp.write(content)
    tmp_path = tmp.name

  bot = ExcelErrorChatbot(
      excel_path=tmp_path,
      unique_columns=_parse_csv(unique_columns),
      allow_negative_columns=_parse_csv(allow_negative_columns),
  )

  session_id = f"sess_{os.path.basename(tmp_path)}"
  SESSIONS[session_id] = bot

  return {
      "session_id": session_id,
      "filename": file.filename,
      "total_errors": len(bot.errors),
      "errors_preview": bot.errors[:20],
  }


@app.post("/chat")
def chat_with_excel(req: ChatRequest):
  bot = SESSIONS.get(req.session_id)
  if not bot:
    raise HTTPException(
        status_code=404,
        detail="Không tìm thấy session_id. Hãy upload file trước.",
    )

  answer = bot.ask(req.question)
  return {
      "session_id": req.session_id,
      "answer": answer,
  }