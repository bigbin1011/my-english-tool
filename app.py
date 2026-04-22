"""
英文單字 App 後端：Excel 上傳寫入 SQLite，並確保 static 資源目錄存在。
"""
from __future__ import annotations

import io
import sqlite3
from pathlib import Path

import pandas as pd
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
IMAGES_DIR = STATIC_DIR / "images"
AUDIO_DIR = STATIC_DIR / "audio"
DB_PATH = BASE_DIR / "words.db"

# Excel 僅匯入「單字」：欄名對應，或整表只有一欄時該欄即為單字
WORD_COLUMN_ALIASES = {"單字": "word", "word": "word", "英文": "word"}


def ensure_static_dirs() -> None:
    IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)


def get_connection() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    conn = get_connection()
    try:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS words (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                word TEXT NOT NULL,
                translation TEXT,
                category TEXT,
                image_url TEXT,
                audio_path TEXT
            )
            """
        )
        conn.commit()
    finally:
        conn.close()


def word_column_only(df: pd.DataFrame) -> pd.DataFrame:
    renames = {
        c: WORD_COLUMN_ALIASES[str(c).strip()]
        for c in df.columns
        if str(c).strip() in WORD_COLUMN_ALIASES
    }
    out = df.rename(columns=renames)
    if "word" in out.columns:
        return out[["word"]].copy()
    if len(df.columns) == 1:
        return pd.DataFrame({"word": df.iloc[:, 0]})
    raise ValueError(
        "Excel 需有一欄標題為「單字」（或 word／英文），"
        "或整張表只有一欄且每列為一個單字。"
    )


# StaticFiles 在掛載時要求目錄已存在，須早於 app.mount
ensure_static_dirs()

app = FastAPI(title="單字卡 API", version="0.1.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/")
async def root_page() -> FileResponse:
    """首頁：先前未註冊 / 導致瀏覽器開根網址為 404。"""
    return FileResponse(STATIC_DIR / "index.html", media_type="text/html; charset=utf-8")


@app.on_event("startup")
def on_startup() -> None:
    ensure_static_dirs()
    init_db()


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/upload_excel")
async def upload_excel(file: UploadFile = File(...)) -> dict:
    if not file.filename:
        raise HTTPException(status_code=400, detail="未提供檔名")

    suffix = Path(file.filename).suffix.lower()
    if suffix != ".xlsx":
        raise HTTPException(
            status_code=400,
            detail="請上傳 Excel 檔（.xlsx，需由 Excel 或相容軟體另存）",
        )

    raw = await file.read()
    if not raw:
        raise HTTPException(status_code=400, detail="檔案為空")

    try:
        df = pd.read_excel(io.BytesIO(raw), engine="openpyxl")
    except Exception as exc:  # noqa: BLE001 — 回傳友善訊息
        raise HTTPException(
            status_code=400,
            detail=f"無法讀取 Excel：{exc}",
        ) from exc

    try:
        df = word_column_only(df)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    df = df.dropna(how="all")
    if df.empty:
        raise HTTPException(status_code=400, detail="沒有可匯入的資料列")

    rows: list[tuple[str]] = []
    for _, row in df.iterrows():
        word = row["word"]
        if pd.isna(word) or str(word).strip() == "":
            continue
        rows.append((str(word).strip(),))

    if not rows:
        raise HTTPException(status_code=400, detail="沒有有效的「單字」欄位內容可匯入")

    conn = get_connection()
    try:
        conn.executemany(
            """
            INSERT INTO words (word, translation, category, image_url, audio_path)
            VALUES (?, NULL, NULL, NULL, NULL)
            """,
            rows,
        )
        conn.commit()
        inserted = len(rows)
    finally:
        conn.close()

    return {
        "message": "匯入成功",
        "filename": file.filename,
        "rows_inserted": inserted,
    }


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("app:app", host="0.0.0.0", port=8000, reload=True)
