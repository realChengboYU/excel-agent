# Make `backend/` importable when tests run from the repo root, so
# `import app.config` / `import app.schemas` resolve.
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
