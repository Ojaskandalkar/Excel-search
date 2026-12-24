"""FastAPI backend serving the offline Excel Agent and HTML UI."""

from pathlib import Path
from threading import RLock

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

from agent import ExcelAgent
from create_excel import create_sample_excel

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_FILE = BASE_DIR / "enterprise_applications.xlsx"

app = FastAPI(title="Offline Excel Agent")
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))

lock = RLock()
agent = ExcelAgent()


def load_sample() -> None:
    with lock:
        if not SAMPLE_FILE.exists():
            create_sample_excel(SAMPLE_FILE)
        agent.load_path(SAMPLE_FILE)


load_sample()


class ChatRequest(BaseModel):
    prompt: str


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    with lock:
        info = agent.get_info()
    return templates.TemplateResponse(request=request, name="index.html", context={"info": info})


@app.post("/upload")
async def upload_excel(file: UploadFile = File(...)):
    name = Path(file.filename or "").name
    if Path(name).suffix.lower() not in {".xlsx", ".xlsm"}:
        raise HTTPException(status_code=400, detail="Please upload a valid .xlsx or .xlsm Excel file.")

    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")

    try:
        with lock:
            agent.load_bytes(content, name)
            info = agent.get_info()
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Could not read Excel file: {exc}") from exc

    return {"message": f"Loaded {name}", "info": info}


@app.post("/chat")
async def chat(req: ChatRequest):
    with lock:
        return agent.ask(req.prompt)


@app.get("/download")
async def download_sample():
    if not SAMPLE_FILE.exists():
        create_sample_excel(SAMPLE_FILE)
    return FileResponse(
        path=str(SAMPLE_FILE),
        filename="enterprise_applications.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/health")
async def health():
    with lock:
        info = agent.get_info()
    return {
        "status": "ok",
        "mode": "offline",
        "workbook": info["filename"],
        "sheets": info["sheet_count"],
        "rows": info["total_rows"],
    }
