from __future__ import annotations

import json
import re
import shutil
import time
import uuid
from dataclasses import dataclass
from pathlib import Path

from app.config import SESSION_TTL_SECONDS, TEMP_ROOT


class SessionNotFoundError(Exception):
    """Raised when a session ID is unknown, invalid, or expired."""


@dataclass(frozen=True)
class SessionRecord:
    session_id: str
    original_filename: str
    output_filename: str
    input_path: Path
    output_path: Path
    file_size_bytes: int
    created_at: float


def sanitize_filename(filename: str) -> str:
    """Return a safe basename stripping any directory components or unsafe characters."""
    base = Path(filename or "workbook.xlsx").name
    cleaned = re.sub(r'[\r\n\t<>:"/\\|?*]+', "_", base).strip(" .")
    return cleaned or "workbook.xlsx"


def make_output_filename(original_filename: str) -> str:
    safe = sanitize_filename(original_filename)
    stem = Path(safe).stem or "workbook"
    return f"{stem}_updated.xlsx"


class SessionStore:
    """Ephemeral UUID-scoped local file store for immutable input & generated output workbooks."""

    def __init__(self, root: Path = TEMP_ROOT, ttl_seconds: int = SESSION_TTL_SECONDS) -> None:
        self.root = root
        self.ttl_seconds = ttl_seconds
        self.root.mkdir(parents=True, exist_ok=True)

    def _validate_session_id(self, session_id: str) -> str:
        try:
            parsed = uuid.UUID(session_id)
        except ValueError as exc:
            raise SessionNotFoundError("Invalid session identifier.") from exc
        return str(parsed)

    def _session_dir(self, session_id: str) -> Path:
        valid_id = self._validate_session_id(session_id)
        return self.root / valid_id

    def cleanup_expired(self) -> None:
        if not self.root.exists():
            return
        cutoff = time.time() - self.ttl_seconds
        for entry in self.root.iterdir():
            if not entry.is_dir():
                continue
            try:
                if entry.stat().st_mtime < cutoff:
                    shutil.rmtree(entry, ignore_errors=True)
            except OSError:
                continue

    def create(self, original_filename: str, content: bytes) -> SessionRecord:
        self.cleanup_expired()
        session_id = str(uuid.uuid4())
        session_dir = self.root / session_id
        session_dir.mkdir(parents=True, exist_ok=False)

        safe_name = sanitize_filename(original_filename)
        out_name = make_output_filename(safe_name)
        input_path = session_dir / "input.xlsx"
        output_path = session_dir / "output.xlsx"
        input_path.write_bytes(content)

        created_at = time.time()
        meta = {
            "session_id": session_id,
            "original_filename": safe_name,
            "output_filename": out_name,
            "file_size_bytes": len(content),
            "created_at": created_at,
        }
        (session_dir / "meta.json").write_text(json.dumps(meta), encoding="utf-8")

        return SessionRecord(
            session_id=session_id,
            original_filename=safe_name,
            output_filename=out_name,
            input_path=input_path,
            output_path=output_path,
            file_size_bytes=len(content),
            created_at=created_at,
        )

    def get(self, session_id: str) -> SessionRecord:
        session_dir = self._session_dir(session_id)
        meta_path = session_dir / "meta.json"
        input_path = session_dir / "input.xlsx"
        if not meta_path.is_file() or not input_path.is_file():
            raise SessionNotFoundError(f"Session '{session_id}' was not found or has expired.")
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        return SessionRecord(
            session_id=meta["session_id"],
            original_filename=meta["original_filename"],
            output_filename=meta["output_filename"],
            input_path=input_path,
            output_path=session_dir / "output.xlsx",
            file_size_bytes=meta["file_size_bytes"],
            created_at=meta["created_at"],
        )

    def delete(self, session_id: str) -> None:
        session_dir = self._session_dir(session_id)
        if session_dir.exists():
            shutil.rmtree(session_dir, ignore_errors=True)
