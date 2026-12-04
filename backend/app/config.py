"""Backend settings, loaded from environment / a repo-root `.env` file."""
import os
from pathlib import Path

from dotenv import load_dotenv
from pydantic import BaseModel

# repo root = <repo>/backend/app/config.py -> up three levels
_ROOT = Path(__file__).resolve().parent.parent.parent
load_dotenv(_ROOT / ".env")

_DEFAULT_BASE_URL = "http://172.168.100.146:4000/v1"
_DEFAULT_MODEL = "smbs/LLM-284B-MXFP4"


class Settings(BaseModel):
    llm_base_url: str = _DEFAULT_BASE_URL
    llm_model: str = _DEFAULT_MODEL
    llm_api_key: str = ""


def load_settings() -> Settings:
    return Settings(
        llm_base_url=os.getenv("LLM_BASE_URL", _DEFAULT_BASE_URL),
        llm_model=os.getenv("LLM_MODEL", _DEFAULT_MODEL),
        llm_api_key=os.getenv("LLM_API_KEY", ""),
    )


def allow_origins() -> list[str]:
    """CORS origins for the dev frontend."""
    return ["http://127.0.0.1:5177", "http://localhost:5177"]
