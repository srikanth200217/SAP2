from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class SheetSchema(BaseModel):
    name: str
    row_count: int = Field(ge=0)
    column_count: int = Field(ge=0)
    headers: list[str]
    sample_rows: list[dict[str, Any]]


class RuleReadiness(BaseModel):
    rule_id: str
    title: str
    ready: bool
    has_source_sheet: bool
    missing_columns: list[str] = Field(default_factory=list)
    duplicate_columns: list[str] = Field(default_factory=list)
    target_sheet_exists: bool = False
    existing_target_sheets: list[str] = Field(default_factory=list)
    errors: list[str] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class SheetPreview(BaseModel):
    rule_id: str
    sheet_name: str
    headers: list[str]
    rows: list[dict[str, Any]]
    total_rows: int = Field(ge=0)


class InspectResponse(BaseModel):
    session_id: str
    filename: str
    file_size_bytes: int
    sheets: list[SheetSchema]
    readiness: RuleReadiness


class TransformRequest(BaseModel):
    replace_existing: bool = False


class RuleReport(BaseModel):
    rule_id: str
    title: str
    source_sheet: str
    target_sheet: str
    action: Literal["created", "replaced"]
    source_row_count: int = Field(ge=0)
    filtered_row_count: int = Field(ge=0)
    duplicates_removed: int = Field(ge=0)
    output_row_count: int = Field(ge=0)
    columns_output: list[str]
    warnings: list[str] = Field(default_factory=list)


class ExecutionReport(BaseModel):
    status: Literal["success", "error"]
    session_id: str
    output_filename: str
    sheets_before: list[str]
    sheets_after: list[str]
    rule_reports: list[RuleReport]
    warnings: list[str] = Field(default_factory=list)
    preview_headers: list[str]
    preview_rows: list[dict[str, Any]]
    total_output_rows: int = Field(ge=0)
    previews: list[SheetPreview] = Field(default_factory=list)
