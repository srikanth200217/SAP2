from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Protocol

from openpyxl.workbook import Workbook

from app.models import RuleReadiness, RuleReport, SheetSchema


class RuleValidationError(Exception):
    """Raised when a workbook does not satisfy a rule's input preconditions."""


class TargetSheetExistsError(Exception):
    """Raised when a rule's target sheet already exists and replacement was not confirmed."""


@dataclass
class RuleExecutionResult:
    report: RuleReport
    preview_headers: list[str]
    preview_rows: list[dict[str, Any]]
    warnings: list[str] = field(default_factory=list)
    cached_formula_values: dict[str, int | float | str] = field(default_factory=dict)


class WorkbookRule(Protocol):
    rule_id: str
    title: str

    def check_readiness(self, sheets: list[SheetSchema]) -> RuleReadiness:
        """Inspect workbook schemas without modifying any file."""

    def apply(
        self,
        workbook: Workbook,
        *,
        replace_existing: bool = False,
        max_preview_rows: int = 100,
    ) -> RuleExecutionResult:
        """Apply this rule to a writable copy of the workbook."""
