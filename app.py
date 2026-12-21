import os
import sqlite3
import subprocess
import sys
import threading
import time
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Optional

from fastapi import Depends, FastAPI, File, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "catalog.db"
INDEX_PATH = BASE_DIR / "index.html"
SCORER_PATH = BASE_DIR / "scorer.py"
SAMPLE_PATH = BASE_DIR / "sample_prices.xlsx"
MAX_UPLOAD_BYTES = 25 * 1024 * 1024
SCORE_LOCK = threading.Lock()
SCORER_TIMEOUT = 120


def require_admin(x_admin_pin: Optional[str] = Header(default=None)):
    """Если ADMIN_PIN задан в окружении — требуем его в заголовке X-Admin-Pin.

    Без ADMIN_PIN доступ свободный (локальный режим).
    """
    expected = os.environ.get("ADMIN_PIN")
    if expected and x_admin_pin != expected:
        raise HTTPException(
            status_code=401,
            detail="Требуется PIN администратора (заголовок X-Admin-Pin)",
        )
    return True


def _db_has_items() -> bool:
    if not DB_PATH.exists() or DB_PATH.stat().st_size == 0:
        return False
    try:
        conn = sqlite3.connect(DB_PATH)
    except sqlite3.Error:
        return False
    try:
        row = conn.execute("SELECT COUNT(*) FROM items").fetchone()
        return bool(row) and row[0] > 0
    except sqlite3.Error:
        return False
    finally:
        conn.close()


def _run_scorer(seed_path: Path, timeout: int = SCORER_TIMEOUT) -> str:
    """Пересчитывает catalog.db через scorer.py.

    scorer.py выбирает самый свежий .xlsx в директории, поэтому «подсвечиваем»
    нужный файл, выставляя ему текущее время модификации.
    """
    if not seed_path.exists():
        raise HTTPException(status_code=500, detail=f"Файл {seed_path.name} не найден")
    now = time.time()
    os.utime(seed_path, (now, now))
    try:
        proc = subprocess.run(
            [sys.executable, str(SCORER_PATH)],
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        raise HTTPException(status_code=504, detail="Пересчёт прайса занял слишком много времени")
    if proc.returncode != 0:
        error = (proc.stderr or proc.stdout or "неизвестная ошибка").strip()
        raise HTTPException(status_code=500, detail=f"Ошибка пересчёта scorer.py: {error[-1200:]}")
    return proc.stdout


def _remove_stray_xlsx(keep_name: Optional[str] = None) -> None:
    """Удаляет временные .xlsx (кроме файла демо-данных)."""
    for path in BASE_DIR.glob("*.xlsx"):
        if keep_name and path.name.lower() == keep_name.lower():
            continue
        path.unlink(missing_ok=True)


@asynccontextmanager
async def lifespan(app: FastAPI):
    # Деплой в пустом контейнере: если база отсутствует/пуста — готовим демо-данные.
    try:
        if not _db_has_items():
            if SAMPLE_PATH.exists():
                with SCORE_LOCK:
                    _run_scorer(SAMPLE_PATH)
                print(f"[startup] catalog.db пересчитан из {SAMPLE_PATH.name}")
            else:
                print(f"[startup] {SAMPLE_PATH.name} не найден — демо-данные не подготовлены")
    except Exception as exc:  # noqa: BLE001 — приложение должно стартовать в любом случае
        print(f"[startup] не удалось подготовить демо-данные: {exc}")
    yield


app = FastAPI(title="PriceScorer", lifespan=lifespan)


def read_items():
    if not DB_PATH.exists():
        raise HTTPException(status_code=503, detail="База данных catalog.db ещё не создана")
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            """
            SELECT id, source_file, name, price, status, category, model, memory,
                   storage_gb, ram_gb, sim_type, region, condition, base_score,
                   median_price, price_adjustment, status_penalty, score, verdict, reason
            FROM items
            ORDER BY score DESC, price ASC, id ASC
            """
        ).fetchall()
        return [dict(row) for row in rows]
    finally:
        conn.close()


@app.get("/", include_in_schema=False)
def index():
    if not INDEX_PATH.exists():
        raise HTTPException(status_code=404, detail="index.html не найден")
    return FileResponse(INDEX_PATH, media_type="text/html; charset=utf-8", headers={"Cache-Control": "no-store"})


@app.get("/api/items")
def get_items():
    return read_items()


@app.post("/api/auth")
async def auth(request: Request):
    """Проверка PIN администратора. Без ADMIN_PIN доступ свободный."""
    expected = os.environ.get("ADMIN_PIN")
    if not expected:
        return {"ok": True, "required": False}

    pin = request.headers.get("x-admin-pin")
    if not pin:
        try:
            payload = await request.json()
        except Exception:  # noqa: BLE001 — тело может отсутствовать или быть не JSON
            payload = None
        if isinstance(payload, dict):
            pin = payload.get("pin")

    if pin != expected:
        raise HTTPException(status_code=401, detail="Неверный PIN администратора")
    return {"ok": True, "required": True}


@app.post("/api/upload")
def upload_price(file: UploadFile = File(...), _: bool = Depends(require_admin)):
    filename = Path((file.filename or "").replace("\\", "/")).name.strip()
    if not filename or not filename.lower().endswith(".xlsx") or filename.startswith("~$"):
        raise HTTPException(status_code=400, detail="Загрузите файл прайса в формате .xlsx")
    content = file.file.read(MAX_UPLOAD_BYTES + 1)
    if not content:
        raise HTTPException(status_code=400, detail="Файл пустой")
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="Файл слишком большой (максимум 25 МБ)")

    # Приводим расширение к нижнему регистру (scorer.py ищет *.xlsx) и не трогаем демо-файл.
    target = BASE_DIR / f"{Path(filename).stem}.xlsx"
    if target.name.lower() == SAMPLE_PATH.name.lower():
        target = BASE_DIR / "upload_prices.xlsx"

    with SCORE_LOCK:
        target.write_bytes(content)
        try:
            _run_scorer(target, timeout=60)
        finally:
            # Безопасность: реальные прайсы не должны храниться на сервере.
            target.unlink(missing_ok=True)

    count = len(read_items())
    return {
        "ok": True,
        "filename": filename,
        "count": count,
        "message": f"Файл {filename} загружен, пересчитано {count} позиций",
    }


@app.post("/api/reset")
def reset_demo(_: bool = Depends(require_admin)):
    """Удаляет временные данные и пересчитывает catalog.db из обезличенного демо-файла."""
    if not SAMPLE_PATH.exists():
        raise HTTPException(status_code=500, detail=f"{SAMPLE_PATH.name} не найден — нечего восстанавливать")
    with SCORE_LOCK:
        _remove_stray_xlsx(keep_name=SAMPLE_PATH.name)
        _run_scorer(SAMPLE_PATH)

    count = len(read_items())
    return {
        "ok": True,
        "count": count,
        "message": f"База сброшена к демо-данным ({count} позиций)",
    }
