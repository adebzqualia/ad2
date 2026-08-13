"""Modèles de données publics du validateur POPS.

Les modèles restent volontairement simples : ils sont sérialisables sans
dépendance externe et constituent le contrat entre l'analyseur, les exports
machine et le rapport HTML.
"""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import date, datetime, time, timezone
from decimal import Decimal
from enum import Enum
import math
from pathlib import Path
import re
from typing import Any, Iterable


class Severity(str, Enum):
    """Niveau d'une anomalie racine."""

    ERROR = "ERROR"
    WARNING = "WARNING"


class Status(str, Enum):
    """Statut consolidé d'un fichier pays."""

    OK = "OK"
    WARNING = "WARNING"
    ERROR = "ERROR"
    NOT_ANALYSED = "NOT_ANALYSED"


@dataclass(slots=True)
class DependencySummary:
    """Impact estimé à partir des formules du classeur envoyé."""

    direct_formula_count: int = 0
    indirect_formula_count: int = 0
    affected_sheets: list[str] = field(default_factory=list)
    example_cells: list[str] = field(default_factory=list)
    truncated: bool = False


@dataclass(slots=True)
class Anomaly:
    """Anomalie racine affichée à l'utilisateur."""

    code: str
    severity: Severity
    title: str
    sheet: str | None = None
    location: str | None = None
    label: str | None = None
    expected: Any = None
    received: Any = None
    confirmed_impacts: list[str] = field(default_factory=list)
    dependencies: DependencySummary = field(default_factory=DependencySummary)
    recommendation: str = ""
    uncertainty: str | None = None
    details: dict[str, Any] = field(default_factory=dict)

    def sort_key(self) -> tuple[Any, ...]:
        severity_rank = 0 if self.severity is Severity.ERROR else 1
        code_rank = {
            "MISSING_SHEET": 0,
            "KPI_ROW_DELETED": 1,
            "KPI_COLUMN_DELETED": 1,
            "KPI_ROW_ADDED": 2,
            "KPI_COLUMN_ADDED": 2,
            "TABLE_CHANGED": 3,
            "DEFINED_NAME_CHANGED": 3,
            "EXTERNAL_LINK_ADDED": 4,
            "REF_ERROR": 5,
            "FORMULA_DELETED": 6,
            "FORMULA_REPLACED": 6,
            "FORMULA_MODIFIED": 6,
            "FORMULA_ADDED": 6,
            "PREFILLED_KPI_CHANGED": 7,
            "PREFILLED_KPI_DELETED": 7,
            "SHEET_ADDED": 8,
            "SHEET_ORDER_CHANGED": 9,
            "KPI_ROW_REORDERED": 9,
            "KPI_COLUMN_REORDERED": 9,
        }.get(self.code, 50)
        return (
            severity_rank,
            code_rank,
            (self.sheet or "").casefold(),
            _natural_key(self.location or ""),
            self.code,
        )


@dataclass(slots=True)
class CountryMetrics:
    sent_sheet_count: int = 0
    received_sheet_count: int = 0
    kpi_sent_rows: int = 0
    kpi_sent_columns: int = 0
    kpi_received_rows: int = 0
    kpi_received_columns: int = 0
    expected_kpi_inputs: int = 0
    completed_kpi_inputs: int = 0
    modified_prefilled_kpi_values: int = 0
    deleted_prefilled_kpi_values: int = 0
    kpi_rows_added: int = 0
    kpi_rows_deleted: int = 0
    kpi_columns_added: int = 0
    kpi_columns_deleted: int = 0
    formulas_replaced_by_values: int = 0
    formulas_added: int = 0
    formulas_deleted: int = 0
    formulas_modified: int = 0
    ref_errors: int = 0
    unexpected_external_links: int = 0
    potentially_affected_sheets: int = 0
    root_anomalies: int = 0


@dataclass(slots=True)
class CountryResult:
    country: str
    file_name: str
    sent_path: str | None
    received_path: str | None
    status: Status = Status.NOT_ANALYSED
    metrics: CountryMetrics = field(default_factory=CountryMetrics)
    anomalies: list[Anomaly] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    analysis_error: str | None = None
    pairing_ambiguous: bool = False

    def finalise(self) -> None:
        """Trie les anomalies et recalcule le statut consolidé."""

        self.anomalies.sort(key=Anomaly.sort_key)
        self.metrics.root_anomalies = len(self.anomalies)
        affected = {
            sheet
            for anomaly in self.anomalies
            for sheet in anomaly.dependencies.affected_sheets
        }
        self.metrics.potentially_affected_sheets = len(affected)
        if (
            self.pairing_ambiguous
            or self.sent_path is None
            or self.received_path is None
        ):
            self.status = Status.NOT_ANALYSED
        elif self.analysis_error:
            self.status = Status.ERROR
        elif any(a.severity is Severity.ERROR for a in self.anomalies):
            self.status = Status.ERROR
        elif self.anomalies:
            self.status = Status.WARNING
        else:
            self.status = Status.OK


@dataclass(slots=True)
class GlobalMetrics:
    expected_country_files: int = 0
    matched_files: int = 0
    missing_received_files: int = 0
    missing_sent_files: int = 0
    ok_countries: int = 0
    warning_countries: int = 0
    error_countries: int = 0
    not_analysed_countries: int = 0
    compliant_percentage: float = 0.0
    analysed_compliant_percentage: float = 0.0
    countries_with_kpi_structure_changes: int = 0
    total_kpi_rows_added: int = 0
    total_kpi_rows_deleted: int = 0
    total_kpi_columns_added: int = 0
    total_kpi_columns_deleted: int = 0
    total_modified_prefilled_kpi_values: int = 0
    total_deleted_prefilled_kpi_values: int = 0
    total_formulas_replaced_by_values: int = 0
    total_formulas_added: int = 0
    total_formulas_modified_or_deleted: int = 0
    total_ref_errors: int = 0
    root_anomalies_by_type: dict[str, int] = field(default_factory=dict)
    root_anomalies_by_severity: dict[str, int] = field(default_factory=dict)
    most_affected_sheets: list[tuple[str, int]] = field(default_factory=list)


@dataclass(slots=True)
class RunResult:
    sent_directory: str
    received_directory: str
    kpi_sheet: str
    countries: list[CountryResult] = field(default_factory=list)
    metrics: GlobalMetrics = field(default_factory=GlobalMetrics)
    discovered_sent_file_count: int | None = None
    generated_at: str = field(
        default_factory=lambda: datetime.now(timezone.utc).isoformat(timespec="seconds")
    )
    tool_version: str = "0.1.0"

    def finalise(self) -> None:
        for country in self.countries:
            country.finalise()

        matched = [
            country
            for country in self.countries
            if country.sent_path is not None and country.received_path is not None
        ]
        expected = [
            country for country in self.countries if country.sent_path is not None
        ]
        expected_count = (
            self.discovered_sent_file_count
            if self.discovered_sent_file_count is not None
            else len(expected)
        )
        self.metrics.expected_country_files = expected_count
        self.metrics.matched_files = len(matched)
        self.metrics.missing_received_files = sum(
            not country.pairing_ambiguous
            and country.sent_path is not None
            and country.received_path is None
            for country in self.countries
        )
        self.metrics.missing_sent_files = sum(
            not country.pairing_ambiguous
            and country.sent_path is None
            and country.received_path is not None
            for country in self.countries
        )
        self.metrics.ok_countries = sum(c.status is Status.OK for c in self.countries)
        self.metrics.warning_countries = sum(
            c.status is Status.WARNING for c in self.countries
        )
        self.metrics.error_countries = sum(
            c.status is Status.ERROR for c in self.countries
        )
        self.metrics.not_analysed_countries = sum(
            c.status is Status.NOT_ANALYSED for c in self.countries
        )
        self.metrics.compliant_percentage = (
            round(100 * self.metrics.ok_countries / expected_count, 1)
            if expected_count
            else 0.0
        )
        self.metrics.analysed_compliant_percentage = (
            round(100 * self.metrics.ok_countries / len(matched), 1) if matched else 0.0
        )
        self.metrics.countries_with_kpi_structure_changes = sum(
            any(
                (
                    c.metrics.kpi_rows_added,
                    c.metrics.kpi_rows_deleted,
                    c.metrics.kpi_columns_added,
                    c.metrics.kpi_columns_deleted,
                )
            )
            for c in matched
        )
        self.metrics.total_kpi_rows_added = sum(
            c.metrics.kpi_rows_added for c in matched
        )
        self.metrics.total_kpi_rows_deleted = sum(
            c.metrics.kpi_rows_deleted for c in matched
        )
        self.metrics.total_kpi_columns_added = sum(
            c.metrics.kpi_columns_added for c in matched
        )
        self.metrics.total_kpi_columns_deleted = sum(
            c.metrics.kpi_columns_deleted for c in matched
        )
        self.metrics.total_modified_prefilled_kpi_values = sum(
            c.metrics.modified_prefilled_kpi_values for c in matched
        )
        self.metrics.total_deleted_prefilled_kpi_values = sum(
            c.metrics.deleted_prefilled_kpi_values for c in matched
        )
        self.metrics.total_formulas_replaced_by_values = sum(
            c.metrics.formulas_replaced_by_values for c in matched
        )
        self.metrics.total_formulas_added = sum(
            c.metrics.formulas_added for c in matched
        )
        self.metrics.total_formulas_modified_or_deleted = sum(
            c.metrics.formulas_modified + c.metrics.formulas_deleted for c in matched
        )
        self.metrics.total_ref_errors = sum(c.metrics.ref_errors for c in matched)

        by_type: dict[str, int] = {}
        by_severity: dict[str, int] = {}
        by_sheet: dict[str, int] = {}
        for country in matched:
            for anomaly in country.anomalies:
                by_type[anomaly.code] = by_type.get(anomaly.code, 0) + 1
                severity = anomaly.severity.value
                by_severity[severity] = by_severity.get(severity, 0) + 1
                if anomaly.sheet:
                    by_sheet[anomaly.sheet] = by_sheet.get(anomaly.sheet, 0) + 1
        self.metrics.root_anomalies_by_type = dict(
            sorted(by_type.items(), key=lambda item: (-item[1], item[0]))
        )
        self.metrics.root_anomalies_by_severity = dict(sorted(by_severity.items()))
        self.metrics.most_affected_sheets = sorted(
            by_sheet.items(), key=lambda item: (-item[1], item[0])
        )[:10]

    def to_dict(self) -> dict[str, Any]:
        return _to_primitive(asdict(self))


def _to_primitive(value: Any) -> Any:
    if isinstance(value, Enum):
        return value.value
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, dict):
        return {str(key): _to_primitive(item) for key, item in value.items()}
    if isinstance(value, (list, tuple, set, frozenset)):
        return [_to_primitive(item) for item in value]
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _natural_key(value: str) -> tuple[Any, ...]:
    return tuple(
        int(part) if part.isdigit() else part.casefold()
        for part in re.split(r"(\d+)", value)
    )


def highest_status(statuses: Iterable[Status]) -> Status:
    rank = {
        Status.NOT_ANALYSED: 0,
        Status.OK: 1,
        Status.WARNING: 2,
        Status.ERROR: 3,
    }
    return max(statuses, key=rank.__getitem__, default=Status.NOT_ANALYSED)
