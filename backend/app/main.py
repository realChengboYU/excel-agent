"""FastAPI app: health, custom CSV import, and the agent endpoint."""
from fastapi import FastAPI, File, Form, UploadFile
from fastapi.middleware.cors import CORSMiddleware

from .agent import run_agent
from .config import allow_origins, load_settings
from .csv_import import parse_csv
from .schemas import AgentRequest, AgentResponse, CsvImportResponse

settings = load_settings()

app = FastAPI(title="Excel Agent")

app.add_middleware(
    CORSMiddleware,
    allow_origins=allow_origins(),
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/api/health")
def health() -> dict:
    return {"ok": True, "model": settings.llm_model}


@app.post("/api/csv/import", response_model=CsvImportResponse)
async def import_csv(
    file: UploadFile = File(...),
    delimiter: str = Form(","),
    encoding: str = Form("utf-8"),
    has_header: bool = Form(True),
) -> CsvImportResponse:
    content = await file.read()
    return parse_csv(content, delimiter, encoding, has_header)


@app.post("/api/agent", response_model=AgentResponse)
def agent(request: AgentRequest) -> AgentResponse:
    return run_agent(settings, request)
