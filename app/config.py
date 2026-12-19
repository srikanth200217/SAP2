from __future__ import annotations

import os
import tempfile
from pathlib import Path

MAX_UPLOAD_BYTES: int = int(os.getenv("SAP_MAX_UPLOAD_BYTES", str(25 * 1024 * 1024)))
MAX_SAMPLE_ROWS: int = 10
MAX_PREVIEW_ROWS: int = 100
SESSION_TTL_SECONDS: int = 60 * 60 * 4  # 4 hours

TEMP_ROOT: Path = Path(
    os.getenv("SAP_TEMP_ROOT", str(Path(tempfile.gettempdir()) / "sap_excel_transformer_sessions"))
)
STATIC_DIR: Path = Path(__file__).resolve().parent / "static"
