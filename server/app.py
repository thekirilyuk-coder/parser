"""
PDF → Word микросервис.

Принимает PDF-файл по HTTP и возвращает .docx с сохранением вёрстки
(колонки, таблицы, картинки, шрифты, отступы).
Конвертацию делает библиотека pdf2docx.
"""

import logging
import os
import shutil
import tempfile
import uuid
from pathlib import Path

from fastapi import BackgroundTasks, FastAPI, File, Header, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pdf2docx import Converter

import fixes
from exact import convert_exact
from structured import convert_structured

fixes.apply()  # исправление пробелов на переносах строк

# ---------- Настройки (можно менять через переменные окружения) ----------
MAX_FILE_MB = int(os.getenv("MAX_FILE_MB", "50"))          # максимальный размер PDF
CONVERT_WORKERS = int(os.getenv("CONVERT_WORKERS", "1"))   # >1 = параллельная обработка страниц
API_KEY = os.getenv("API_KEY", "")                         # если задан — нужен заголовок X-API-Key

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("pdf2word")

app = FastAPI(
    title="PDF → Word",
    description="Конвертирует PDF в DOCX с сохранением вёрстки",
    version="1.0.0",
)


def _check_key(key: str | None) -> None:
    if API_KEY and key != API_KEY:
        raise HTTPException(status_code=401, detail="Неверный или отсутствующий X-API-Key")


INDEX_HTML = r"""<!doctype html><html lang="ru"><head><meta charset="utf-8">
<title>PDF → Word</title><meta name="viewport" content="width=device-width,initial-scale=1">
<style>
 body{font-family:-apple-system,Segoe UI,Roboto,sans-serif;background:#f5f5f7;margin:0;display:flex;
      min-height:100vh;align-items:center;justify-content:center;color:#1d1d1f}
 .card{background:#fff;border-radius:20px;padding:40px;width:min(480px,90vw);box-shadow:0 8px 30px #0001;text-align:center}
 h1{margin:0 0 6px;font-size:24px} p{color:#6e6e73;margin:0 0 24px}
 #drop{border:2px dashed #c7c7cc;border-radius:14px;padding:40px 20px;cursor:pointer;transition:.2s}
 #drop.over{border-color:#0071e3;background:#0071e30d}
 #status{margin-top:20px;min-height:24px} .err{color:#d70015} .ok{color:#248a3d}
 small{display:block;margin-top:24px;color:#8e8e93}
</style></head><body><div class="card">
<h1>PDF → Word</h1><p>Работает только на этом компьютере. Файлы никуда не отправляются.</p>
<div id="drop">Перетащите PDF сюда<br>или нажмите, чтобы выбрать</div>
<input id="f" type="file" accept="application/pdf,.pdf" hidden>
<div id="status"></div>
<small>Файлы удаляются сразу после конвертации</small></div>
<script>
const drop=document.getElementById('drop'),inp=document.getElementById('f'),st=document.getElementById('status');
drop.onclick=()=>inp.click();
drop.ondragover=e=>{e.preventDefault();drop.classList.add('over')};
drop.ondragleave=()=>drop.classList.remove('over');
drop.ondrop=e=>{e.preventDefault();drop.classList.remove('over');if(e.dataTransfer.files[0])go(e.dataTransfer.files[0])};
inp.onchange=()=>{if(inp.files[0])go(inp.files[0]);inp.value=''};
async function go(file){
  st.className='';st.textContent='Конвертирую «'+file.name+'»…';
  const fd=new FormData();fd.append('file',file);
  try{
    const r=await fetch('/convert',{method:'POST',body:fd});
    if(!r.ok){const j=await r.json().catch(()=>({}));throw new Error(j.detail||('Ошибка '+r.status))}
    const b=await r.blob(),a=document.createElement('a');
    a.href=URL.createObjectURL(b);a.download=file.name.replace(/\.pdf$/i,'')+'.docx';a.click();
    st.className='ok';st.textContent='Готово! Файл скачан.';
  }catch(e){st.className='err';st.textContent=e.message}
}
</script></body></html>"""


@app.get("/", response_class=HTMLResponse)
def index():
    """Простая страница: перетащил PDF — скачал Word."""
    return INDEX_HTML


@app.get("/health")
def health():
    """Проверка, что сервис жив (для Docker/Kubernetes)."""
    return {"status": "ok"}


@app.post("/convert")
async def convert(
    background: BackgroundTasks,
    file: UploadFile = File(..., description="PDF-файл"),
    start: int = Query(0, ge=0, description="С какой страницы начать (с нуля)"),
    end: int | None = Query(None, ge=1, description="До какой страницы (не включая)"),
    password: str | None = Query(None, description="Пароль, если PDF защищён"),
    mode: str = Query("word", pattern="^(word|exact|flow)$",
                      description="word — обычный документ Word, похожий на PDF (по умолчанию); "
                                  "exact — точная копия (строки по координатам); "
                                  "flow — старый режим pdf2docx"),
    x_api_key: str | None = Header(None),
):
    _check_key(x_api_key)

    if not (file.filename or "").lower().endswith(".pdf") and file.content_type != "application/pdf":
        raise HTTPException(status_code=400, detail="Нужен файл в формате PDF")

    workdir = Path(tempfile.mkdtemp(prefix="pdf2word_"))
    background.add_task(shutil.rmtree, workdir, ignore_errors=True)  # убираем за собой после ответа

    pdf_path = workdir / "input.pdf"
    docx_path = workdir / "output.docx"

    # Сохраняем файл на диск, следя за размером
    size = 0
    with open(pdf_path, "wb") as f:
        while chunk := await file.read(1024 * 1024):
            size += len(chunk)
            if size > MAX_FILE_MB * 1024 * 1024:
                raise HTTPException(status_code=413, detail=f"Файл больше {MAX_FILE_MB} МБ")
            f.write(chunk)

    with open(pdf_path, "rb") as f:
        if f.read(5) != b"%PDF-":
            raise HTTPException(status_code=400, detail="Файл не похож на PDF")

    job = uuid.uuid4().hex[:8]
    log.info("[%s] конвертация %s (%.1f КБ)", job, file.filename, size / 1024)

    try:
        if mode == "word":
            convert_structured(str(pdf_path), str(docx_path), password=password, start=start, end=end)
        elif mode == "exact":
            convert_exact(str(pdf_path), str(docx_path), password=password, start=start, end=end)
        else:
            _convert_flow(str(pdf_path), str(docx_path), password, start, end)
    except Exception as e:  # битый PDF, неверный пароль и т.п.
        log.exception("[%s] ошибка", job)
        raise HTTPException(status_code=422, detail=f"Не удалось сконвертировать PDF: {e}")

    out_name = Path(file.filename or "document.pdf").stem + ".docx"
    log.info("[%s] готово (%s)", job, mode)
    return FileResponse(
        docx_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=out_name,
    )


def _convert_flow(pdf_path, docx_path, password, start, end):
    """Режим «для редактирования»: pdf2docx собирает абзацы и таблицы."""
    cv = Converter(pdf_path, password=password)
    try:
        kwargs = {"start": start, "end": end}
        if CONVERT_WORKERS > 1:
            kwargs.update(multi_processing=True, cpu_count=CONVERT_WORKERS)
        cv.convert(docx_path, **kwargs)
    finally:
        cv.close()
