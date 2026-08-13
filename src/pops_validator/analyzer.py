"""Moteur de comparaison des classeurs POPS envoyés et reçus.

L'analyse est volontairement pragmatique. Elle aligne d'abord les lignes et
colonnes de la feuille KPI au moyen de signatures stables, puis compare les
cellules alignées. Les changements structurels deviennent des anomalies
racines et absorbent les différences secondaires qu'un simple diff absolu
aurait multipliées.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
import re
from typing import Any, Iterable, Iterator, Sequence

from openpyxl.cell.cell import MergedCell
from openpyxl.formula import Tokenizer
from openpyxl.utils import get_column_letter

from .formulas import (
    CellReference,
    FormulaDependencyGraph,
    contains_external_reference,
    contains_ref_error,
    is_formula,
    normalise_formula,
)
from .models import Anomaly, CountryMetrics, CountryResult, DependencySummary, Severity
from .workbook_io import inspect_external_links, load_workbook_for_analysis


@dataclass(slots=True, frozen=True)
class AxisItem:
    index: int
    signature: str
    label: str


@dataclass(slots=True)
class AxisAlignment:
    mapping: dict[int, int]
    deleted: list[AxisItem]
    added: list[AxisItem]
    reordered: bool = False
    confidence: str = "high"
    note: str | None = None


@dataclass(slots=True, frozen=True)
class SheetBounds:
    min_row: int
    min_column: int
    max_row: int
    max_column: int

    @property
    def row_count(self) -> int:
        return max(0, self.max_row - self.min_row + 1)

    @property
    def column_count(self) -> int:
        return max(0, self.max_column - self.min_column + 1)


def analyse_pair(
    sent_path: str | Path,
    received_path: str | Path,
    *,
    kpi_sheet: str = "KPIs",
    country: str | None = None,
    compare_all_formulas: bool = True,
) -> CountryResult:
    """Analyse une paire sans jamais modifier ni sauvegarder les entrées."""

    sent_path = Path(sent_path)
    received_path = Path(received_path)
    result = CountryResult(
        country=country or sent_path.stem,
        file_name=sent_path.name,
        sent_path=str(sent_path.resolve()),
        received_path=str(received_path.resolve()),
    )
    sent_wb = None
    received_wb = None
    try:
        sent_wb = load_workbook_for_analysis(sent_path)
        received_wb = load_workbook_for_analysis(received_path)
        result.metrics.sent_sheet_count = len(sent_wb.sheetnames)
        result.metrics.received_sheet_count = len(received_wb.sheetnames)
        graph = FormulaDependencyGraph(sent_wb)

        suppressed_sheets = _compare_sheet_structure(
            sent_wb.sheetnames, received_wb.sheetnames, result
        )
        if kpi_sheet not in sent_wb.sheetnames:
            result.anomalies.append(
                Anomaly(
                    code="MISSING_SHEET",
                    severity=Severity.ERROR,
                    title="Feuille KPI absente du modèle envoyé",
                    sheet=kpi_sheet,
                    expected=f"Feuille {kpi_sheet} présente dans le modèle",
                    received="Feuille absente du modèle envoyé",
                    recommendation=(
                        "Vérifier le modèle POPS et le paramètre --kpi-sheet avant "
                        "de relancer l'analyse."
                    ),
                )
            )
        if kpi_sheet in sent_wb.sheetnames and kpi_sheet in received_wb.sheetnames:
            kpi_context = _compare_kpi_sheet(
                sent_wb[kpi_sheet], received_wb[kpi_sheet], result, graph
            )
        else:
            kpi_context = None

        _compare_defined_names(sent_wb, received_wb, result)
        _compare_tables(sent_wb, received_wb, result, suppressed_sheets)
        _compare_external_references(
            sent_wb,
            received_wb,
            result,
            sent_path=sent_path,
            received_path=received_path,
        )
        if compare_all_formulas:
            _compare_formulas(
                sent_wb,
                received_wb,
                result,
                graph,
                suppressed_sheets=suppressed_sheets,
                kpi_context=kpi_context,
            )
        _deduplicate_table_structure_effects(result)
        _group_similar_anomalies(result)
        result.finalise()
        return result
    except Exception as exc:  # isoler une corruption à un seul pays
        result.analysis_error = f"{type(exc).__name__}: {exc}"
        result.notes.append(
            "Le classeur n'a pas pu être analysé complètement; vérifier qu'il "
            "s'agit d'un fichier .xlsx valide et non chiffré."
        )
        result.finalise()
        return result
    finally:
        if sent_wb is not None:
            sent_wb.close()
        if received_wb is not None:
            received_wb.close()


def _compare_sheet_structure(
    sent_names: Sequence[str], received_names: Sequence[str], result: CountryResult
) -> set[str]:
    missing = [name for name in sent_names if name not in received_names]
    added = [name for name in received_names if name not in sent_names]
    for sheet in missing:
        result.anomalies.append(
            Anomaly(
                code="MISSING_SHEET",
                severity=Severity.ERROR,
                title="Feuille attendue absente",
                sheet=sheet,
                expected="Feuille présente",
                received="Feuille absente",
                confirmed_impacts=[
                    "La logique et les données de cette feuille ne sont plus disponibles."
                ],
                recommendation=(
                    "Demander au pays de repartir du modèle envoyé et de ne saisir "
                    "que les cellules prévues."
                ),
            )
        )
    for sheet in added:
        result.anomalies.append(
            Anomaly(
                code="SHEET_ADDED",
                severity=Severity.WARNING,
                title="Feuille ajoutée",
                sheet=sheet,
                expected="Feuille non présente dans le modèle",
                received="Feuille ajoutée",
                recommendation=(
                    "Confirmer que cette feuille est volontaire et qu'elle ne remplace "
                    "aucune saisie attendue dans KPIs."
                ),
            )
        )
    common_sent = [name for name in sent_names if name in received_names]
    common_received = [name for name in received_names if name in sent_names]
    if common_sent != common_received and not missing:
        result.anomalies.append(
            Anomaly(
                code="SHEET_ORDER_CHANGED",
                severity=Severity.WARNING,
                title="Ordre des feuilles modifié",
                expected=" → ".join(common_sent),
                received=" → ".join(common_received),
                recommendation="Vérifier que la réorganisation était volontaire.",
            )
        )
    return set(missing)


def effective_bounds(ws: Any) -> SheetBounds:
    """Bornes des cellules réellement porteuses de contenu ou de structure."""

    table_ranges = list(ws.tables.values())
    if table_ranges:
        from openpyxl.utils.cell import range_boundaries

        bounds = [range_boundaries(table.ref) for table in table_ranges]
        return SheetBounds(
            min(item[1] for item in bounds),
            min(item[0] for item in bounds),
            max(item[3] for item in bounds),
            max(item[2] for item in bounds),
        )

    coordinates: list[tuple[int, int]] = []
    cells = getattr(ws, "_cells", {})
    for (row, column), cell in cells.items():
        if isinstance(cell, MergedCell):
            continue
        if (
            cell.value is not None
            or cell.comment is not None
            or cell.hyperlink is not None
        ):
            coordinates.append((row, column))
    for merged in ws.merged_cells.ranges:
        coordinates.extend(
            [(merged.min_row, merged.min_col), (merged.max_row, merged.max_col)]
        )
    if not coordinates:
        return SheetBounds(1, 1, 0, 0)
    return SheetBounds(
        min(row for row, _ in coordinates),
        min(column for _, column in coordinates),
        max(row for row, _ in coordinates),
        max(column for _, column in coordinates),
    )


def _compare_kpi_sheet(
    sent_ws: Any, received_ws: Any, result: CountryResult, graph: FormulaDependencyGraph
) -> dict[str, Any]:
    sent_bounds = effective_bounds(sent_ws)
    received_bounds = effective_bounds(received_ws)
    metrics = result.metrics

    header_row = _detect_header_row(sent_ws, sent_bounds)
    received_header_row = _detect_header_row(received_ws, received_bounds)
    sent_bounds = _kpi_logical_bounds(sent_ws, sent_bounds, header_row)
    received_bounds = _kpi_logical_bounds(
        received_ws, received_bounds, received_header_row
    )
    metrics.kpi_sent_rows = sent_bounds.row_count
    metrics.kpi_sent_columns = sent_bounds.column_count
    metrics.kpi_received_rows = received_bounds.row_count
    metrics.kpi_received_columns = received_bounds.column_count
    sent_header_depth = _header_depth(sent_ws, sent_bounds, header_row)
    received_header_depth = _header_depth(
        received_ws, received_bounds, received_header_row
    )
    data_start = min(sent_bounds.max_row + 1, header_row + sent_header_depth)
    received_data_start = min(
        received_bounds.max_row + 1, received_header_row + received_header_depth
    )
    label_columns = _detect_label_columns(sent_ws, sent_bounds, header_row, data_start)
    received_label_columns = _detect_label_columns(
        received_ws, received_bounds, received_header_row, received_data_start
    )

    sent_columns = _column_axis(
        sent_ws, sent_bounds, header_row, sent_header_depth, data_start
    )
    received_columns = _column_axis(
        received_ws,
        received_bounds,
        received_header_row,
        received_header_depth,
        received_data_start,
    )
    sent_rows = _row_axis(sent_ws, sent_bounds, data_start, label_columns)
    received_rows = _row_axis(
        received_ws, received_bounds, received_data_start, received_label_columns
    )
    column_alignment = _align_axis(sent_columns, received_columns)
    row_alignment = _align_axis(sent_rows, received_rows)

    metrics.kpi_rows_deleted = len(row_alignment.deleted)
    metrics.kpi_rows_added = len(row_alignment.added)
    metrics.kpi_columns_deleted = len(column_alignment.deleted)
    metrics.kpi_columns_added = len(column_alignment.added)

    structural_cells: list[CellReference] = []
    structural_groups: list[tuple[Anomaly, list[CellReference]]] = []
    structural_anomalies = _structure_anomalies(
        sent_ws,
        row_alignment,
        column_alignment,
        result,
        graph,
        structural_cells,
        structural_groups,
    )
    result.anomalies.extend(structural_anomalies)

    _count_expected_kpi_inputs(
        sent_ws,
        sent_rows,
        sent_columns,
        label_columns,
        result,
    )

    _compare_aligned_kpi_values(
        sent_ws,
        received_ws,
        row_alignment,
        column_alignment,
        result,
        graph,
        label_columns,
    )
    if row_alignment.reordered:
        result.anomalies.append(
            Anomaly(
                code="KPI_ROW_REORDERED",
                severity=Severity.WARNING,
                title="Ordre des lignes KPI modifié",
                sheet=sent_ws.title,
                recommendation="Confirmer que le réordonnancement était volontaire.",
                uncertainty=row_alignment.note,
            )
        )
    if column_alignment.reordered:
        result.anomalies.append(
            Anomaly(
                code="KPI_COLUMN_REORDERED",
                severity=Severity.WARNING,
                title="Ordre des colonnes KPI modifié",
                sheet=sent_ws.title,
                recommendation="Confirmer que le réordonnancement était volontaire.",
                uncertainty=column_alignment.note,
            )
        )
    return {
        "sheet": sent_ws.title,
        "row_mapping": row_alignment.mapping,
        "column_mapping": column_alignment.mapping,
        "received_to_sent_rows": {
            received: sent for sent, received in row_alignment.mapping.items()
        },
        "received_to_sent_columns": {
            received: sent for sent, received in column_alignment.mapping.items()
        },
        "structural_change": bool(
            row_alignment.deleted
            or row_alignment.added
            or column_alignment.deleted
            or column_alignment.added
        ),
        "structural_cells": structural_cells,
        "structural_groups": structural_groups,
        "sent_data_start": data_start,
        "received_data_start": received_data_start,
    }


def _kpi_logical_bounds(ws: Any, bounds: SheetBounds, header_row: int) -> SheetBounds:
    """Réduit les bornes aux cellules connectées à la zone KPI principale.

    En l'absence de table Excel explicite, une note isolée en Z100 ne doit pas
    devenir 95 lignes et 20 colonnes KPI. La zone retenue est la composante de
    lignes/colonnes non vides qui part du coin supérieur gauche utile, en tolérant
    une ligne vide interne (qui reste un changement structurel significatif).
    """

    if ws.tables or bounds.row_count == 0:
        return bounds
    max_scan_rows = min(bounds.max_row, bounds.min_row + 4999)
    max_scan_columns = min(bounds.max_column, bounds.min_column + 499)
    row_nonempty = {
        row: any(
            ws.cell(row, column).value not in (None, "")
            for column in range(bounds.min_column, max_scan_columns + 1)
        )
        for row in range(bounds.min_row, max_scan_rows + 1)
    }
    last_row = header_row
    blank_run = 0
    for row in range(header_row, max_scan_rows + 1):
        if row_nonempty[row]:
            last_row = row
            blank_run = 0
        else:
            blank_run += 1
            if blank_run >= 2:
                break

    column_nonempty = {
        column: any(
            ws.cell(row, column).value not in (None, "")
            for row in range(header_row, last_row + 1)
        )
        for column in range(bounds.min_column, max_scan_columns + 1)
    }
    last_column = bounds.min_column
    blank_run = 0
    for column in range(bounds.min_column, max_scan_columns + 1):
        if column_nonempty[column]:
            last_column = column
            blank_run = 0
        else:
            blank_run += 1
            if blank_run >= 2:
                break
    return SheetBounds(bounds.min_row, bounds.min_column, last_row, last_column)


def _detect_header_row(ws: Any, bounds: SheetBounds) -> int:
    if bounds.row_count == 0:
        return 1
    scan_end = min(bounds.max_row, bounds.min_row + 19)
    best_row = bounds.min_row
    best_score = float("-inf")
    keywords = (
        "kpi",
        "indicateur",
        "indicator",
        "code",
        "libell",
        "jan",
        "year",
        "année",
        "month",
        "mois",
    )
    for row in range(bounds.min_row, scan_end + 1):
        values = [
            ws.cell(row, column).value
            for column in range(bounds.min_column, bounds.max_column + 1)
        ]
        non_empty = [value for value in values if value not in (None, "")]
        text_count = sum(
            isinstance(value, str) and not is_formula(value) for value in non_empty
        )
        keyword_count = sum(
            any(word in str(value).casefold() for word in keywords)
            for value in non_empty
        )
        formula_penalty = sum(is_formula(value) for value in non_empty)
        score = (
            len(non_empty) + text_count * 1.5 + keyword_count * 3 - formula_penalty * 2
        )
        if score > best_score:
            best_score, best_row = score, row
    return best_row


def _header_depth(ws: Any, bounds: SheetBounds, header_row: int) -> int:
    depth = 1
    header_words = (
        "jan",
        "feb",
        "fév",
        "mar",
        "apr",
        "avr",
        "may",
        "mai",
        "jun",
        "juin",
        "jul",
        "juil",
        "aug",
        "aoû",
        "sep",
        "oct",
        "nov",
        "dec",
        "déc",
        "actual",
        "réel",
        "budget",
        "forecast",
        "prévision",
    )
    for row in range(header_row + 1, min(bounds.max_row, header_row + 2) + 1):
        values = [
            ws.cell(row, column).value
            for column in range(bounds.min_column, bounds.max_column + 1)
        ]
        non_empty = [value for value in values if value not in (None, "")]
        if not non_empty:
            break
        normalised = [_normalise_text(value) for value in non_empty]
        leading_blank = values[0] in (None, "")
        header_keyword_count = sum(
            any(word in value for word in header_words) for value in normalised
        )
        if len(non_empty) >= 2 and (leading_blank or header_keyword_count >= 2):
            depth += 1
        else:
            break
    return depth


def _detect_label_columns(
    ws: Any, bounds: SheetBounds, header_row: int, data_start: int
) -> list[int]:
    candidates: list[tuple[float, int]] = []
    keyword_candidates: list[tuple[float, int]] = []
    sample_end = min(bounds.max_row, data_start + 99)
    for column in range(bounds.min_column, bounds.max_column + 1):
        header = " ".join(
            _normalise_text(ws.cell(row, column).value)
            for row in range(max(bounds.min_row, header_row - 1), data_start)
        )
        values = [
            ws.cell(row, column).value for row in range(data_start, sample_end + 1)
        ]
        non_empty = [
            value
            for value in values
            if value not in (None, "") and not is_formula(value)
        ]
        text_ratio = sum(isinstance(value, str) for value in non_empty) / max(
            1, len(non_empty)
        )
        unique_ratio = len({_normalise_text(value) for value in non_empty}) / max(
            1, len(non_empty)
        )
        keyword = any(
            word in header
            for word in (
                "kpi",
                "code",
                "libell",
                "indicateur",
                "indicator",
                "description",
                "nom",
                "name",
            )
        )
        score = (
            text_ratio * 2
            + unique_ratio
            + (3 if keyword else 0)
            - (column - bounds.min_column) * 0.05
        )
        if score >= 1.35:
            candidates.append((score, column))
            if keyword:
                keyword_candidates.append((score, column))
    if keyword_candidates:
        keyword_candidates.sort(key=lambda item: (-item[0], item[1]))
        return sorted(column for _, column in keyword_candidates[:3])
    if not candidates:
        return [bounds.min_column]
    candidates.sort(key=lambda item: (-item[0], item[1]))
    # Sans en-tête sémantique, une seule ancre réduit le risque de prendre
    # une colonne de saisie textuelle pour un identifiant structurel.
    return [candidates[0][1]]


def _column_axis(
    ws: Any, bounds: SheetBounds, header_row: int, depth: int, data_start: int
) -> list[AxisItem]:
    items: list[AxisItem] = []
    for column in range(bounds.min_column, bounds.max_column + 1):
        parts = [
            _normalise_text(ws.cell(row, column).value)
            for row in range(
                header_row, min(bounds.max_row, header_row + depth - 1) + 1
            )
            if ws.cell(row, column).value not in (None, "")
        ]
        signature = " | ".join(parts)
        if not signature:
            # Une colonne d'en-tête vide reste une colonne logique. Sa position
            # relative est plus stable que les valeurs saisies par le pays.
            signature = f"colonne_sans_entete:{column - bounds.min_column}"
        items.append(
            AxisItem(column, signature, " / ".join(parts) or get_column_letter(column))
        )
    return items


def _row_axis(
    ws: Any, bounds: SheetBounds, data_start: int, label_columns: Sequence[int]
) -> list[AxisItem]:
    items: list[AxisItem] = []
    for row in range(data_start, bounds.max_row + 1):
        labels = [
            _normalise_text(ws.cell(row, column).value)
            for column in label_columns
            if ws.cell(row, column).value not in (None, "")
        ]
        if labels:
            signature = " | ".join(labels)
            label = " / ".join(
                str(ws.cell(row, column).value)
                for column in label_columns
                if ws.cell(row, column).value not in (None, "")
            )
        else:
            signature = f"ligne_sans_libelle:{row - data_start}"
            label = f"Ligne {row}"
        items.append(AxisItem(row, signature, label))
    return items


def _align_axis(
    sent: Sequence[AxisItem], received: Sequence[AxisItem]
) -> AxisAlignment:
    sent_signatures = [item.signature for item in sent]
    received_signatures = [item.signature for item in received]
    sent_counts = Counter(sent_signatures)
    received_counts = Counter(received_signatures)
    mapping: dict[int, int] = {}
    matched_received: set[int] = set()
    for sent_item in sent:
        if (
            sent_counts[sent_item.signature]
            == received_counts[sent_item.signature]
            == 1
        ):
            received_item = next(
                item for item in received if item.signature == sent_item.signature
            )
            mapping[sent_item.index] = received_item.index
            matched_received.add(received_item.index)

    unmatched_sent = [item for item in sent if item.index not in mapping]
    unmatched_received = [
        item for item in received if item.index not in matched_received
    ]
    matcher = SequenceMatcher(
        a=[item.signature for item in unmatched_sent],
        b=[item.signature for item in unmatched_received],
        autojunk=False,
    )
    for block in matcher.get_matching_blocks():
        for offset in range(block.size):
            left = unmatched_sent[block.a + offset]
            right = unmatched_received[block.b + offset]
            mapping[left.index] = right.index
            matched_received.add(right.index)

    deleted = [item for item in sent if item.index not in mapping]
    added = [item for item in received if item.index not in matched_received]
    pairs = [
        (item.index, mapping[item.index]) for item in sent if item.index in mapping
    ]
    received_order = [right for _, right in pairs]
    reordered = received_order != sorted(received_order) and not (deleted or added)
    duplicate_signatures = {
        signature
        for signature, count in sent_counts.items()
        if count > 1 and received_counts[signature] > 0
    }
    confidence = "medium" if duplicate_signatures else "high"
    note = (
        "Certains libellés sont dupliqués; l'alignement a utilisé leur ordre et le contexte."
        if duplicate_signatures
        else None
    )
    return AxisAlignment(mapping, deleted, added, reordered, confidence, note)


def _structure_anomalies(
    sent_ws: Any,
    rows: AxisAlignment,
    columns: AxisAlignment,
    result: CountryResult,
    graph: FormulaDependencyGraph,
    structural_cells: list[CellReference],
    structural_groups: list[tuple[Anomaly, list[CellReference]]],
) -> list[Anomaly]:
    anomalies: list[Anomaly] = []
    configs = [
        (
            "KPI_ROW_DELETED",
            "Ligne KPI supprimée",
            Severity.ERROR,
            rows.deleted,
            "row",
            "Demander une nouvelle version issue du modèle d'origine.",
        ),
        (
            "KPI_ROW_ADDED",
            "Ligne KPI ajoutée",
            Severity.ERROR,
            rows.added,
            "row",
            "Vérifier le besoin de cette ligne et restaurer la structure du modèle.",
        ),
        (
            "KPI_COLUMN_DELETED",
            "Colonne KPI supprimée",
            Severity.ERROR,
            columns.deleted,
            "column",
            "Demander une nouvelle version issue du modèle d'origine.",
        ),
        (
            "KPI_COLUMN_ADDED",
            "Colonne KPI ajoutée",
            Severity.ERROR,
            columns.added,
            "column",
            "Vérifier le besoin de cette colonne et restaurer la structure du modèle.",
        ),
    ]
    for code, title, severity, items, axis, recommendation in configs:
        for block in _contiguous_blocks(items):
            start, end = block[0], block[-1]
            if axis == "row":
                location = (
                    str(start.index)
                    if start.index == end.index
                    else f"{start.index}:{end.index}"
                )
                cells = [
                    CellReference(
                        sent_ws.title, f"{get_column_letter(column)}{item.index}"
                    )
                    for item in block
                    for column in range(1, min(sent_ws.max_column, 200) + 1)
                ]
            else:
                location = (
                    get_column_letter(start.index)
                    if start.index == end.index
                    else f"{get_column_letter(start.index)}:{get_column_letter(end.index)}"
                )
                cells = [
                    CellReference(
                        sent_ws.title, f"{get_column_letter(item.index)}{row}"
                    )
                    for item in block
                    for row in range(1, min(sent_ws.max_row, 5000) + 1)
                ]
            dependencies = graph.impact_for_cells(
                cells, max_nodes=5000, max_examples=12
            )
            anomaly = Anomaly(
                code=code,
                severity=severity,
                title=title if len(block) == 1 else f"{len(block)} {title.casefold()}s",
                sheet=sent_ws.title,
                location=location,
                label="; ".join(item.label for item in block[:5]),
                expected=(
                    "Présent dans le modèle"
                    if "DELETED" in code
                    else "Absent du modèle"
                ),
                received="Supprimé" if "DELETED" in code else "Ajouté",
                dependencies=dependencies,
                recommendation=recommendation,
                uncertainty=(rows.note if axis == "row" else columns.note),
                details={"count": len(block), "axis": axis},
            )
            anomalies.append(anomaly)
            if "DELETED" in code:
                structural_cells.extend(cells)
                structural_groups.append((anomaly, cells))
    return anomalies


def _compare_aligned_kpi_values(
    sent_ws: Any,
    received_ws: Any,
    rows: AxisAlignment,
    columns: AxisAlignment,
    result: CountryResult,
    graph: FormulaDependencyGraph,
    label_columns: Sequence[int],
) -> None:
    for sent_row, received_row in sorted(rows.mapping.items()):
        label = _row_label(sent_ws, sent_row, label_columns)
        for sent_column, received_column in sorted(columns.mapping.items()):
            sent_cell = sent_ws.cell(sent_row, sent_column)
            received_cell = received_ws.cell(received_row, received_column)
            sent_value, received_value = sent_cell.value, received_cell.value
            if is_formula(sent_value):
                continue
            if sent_column in label_columns:
                continue
            if _is_expected_input(sent_value):
                if _is_completed_input(received_value):
                    result.metrics.completed_kpi_inputs += 1
                continue
            if sent_value in (None, "") or not _is_business_value(sent_value):
                continue
            if _values_equal(sent_value, received_value):
                continue
            is_deleted = received_value in (None, "")
            if is_deleted:
                result.metrics.deleted_prefilled_kpi_values += 1
                code = "PREFILLED_KPI_DELETED"
                title = "Valeur KPI préremplie supprimée"
            else:
                result.metrics.modified_prefilled_kpi_values += 1
                code = "PREFILLED_KPI_CHANGED"
                title = "Valeur KPI préremplie modifiée"
            dependencies = graph.impact_summary(
                sent_ws.title, sent_cell.coordinate, max_examples=10
            )
            result.anomalies.append(
                Anomaly(
                    code=code,
                    severity=Severity.WARNING,
                    title=title,
                    sheet=sent_ws.title,
                    location=sent_cell.coordinate,
                    label=label,
                    expected=_serialisable_value(sent_value),
                    received=_serialisable_value(received_value),
                    dependencies=dependencies,
                    recommendation="Confirmer la modification avec le pays ou restaurer la valeur du modèle.",
                )
            )


def _count_expected_kpi_inputs(
    sent_ws: Any,
    rows: Sequence[AxisItem],
    columns: Sequence[AxisItem],
    label_columns: Sequence[int],
    result: CountryResult,
) -> None:
    result.metrics.expected_kpi_inputs = sum(
        _is_expected_input(sent_ws.cell(row.index, column.index).value)
        for row in rows
        for column in columns
        if column.index not in label_columns
    )


def _compare_formulas(
    sent_wb: Any,
    received_wb: Any,
    result: CountryResult,
    graph: FormulaDependencyGraph,
    *,
    suppressed_sheets: set[str],
    kpi_context: dict[str, Any] | None,
) -> None:
    for sheet_name in sent_wb.sheetnames:
        if sheet_name in suppressed_sheets or sheet_name not in received_wb.sheetnames:
            continue
        sent_ws = sent_wb[sheet_name]
        received_ws = received_wb[sheet_name]
        if kpi_context and sheet_name == kpi_context["sheet"]:
            cell_pairs = _mapped_cell_pairs(sent_ws, received_ws, kpi_context)
        elif effective_bounds(sent_ws) != effective_bounds(received_ws):
            result.notes.append(
                f"{sheet_name}: dimensions utiles différentes hors KPIs; comparaison de formules limitée aux coordonnées communes."
            )
            cell_pairs = _same_coordinate_pairs(sent_ws, received_ws)
        else:
            cell_pairs = _same_coordinate_pairs(sent_ws, received_ws)

        for sent_cell, received_cell in cell_pairs:
            sent_value, received_value = sent_cell.value, received_cell.value
            sent_formula = is_formula(sent_value)
            received_formula = is_formula(received_value)
            new_ref_error = _cell_has_ref_error(
                received_cell
            ) and not _cell_has_ref_error(sent_cell)
            ref_anomaly: Anomaly | None = None
            if new_ref_error:
                result.metrics.ref_errors += 1
                ref_anomaly = Anomaly(
                    code="REF_ERROR",
                    severity=Severity.ERROR,
                    title="Référence Excel cassée (#REF!)",
                    sheet=sheet_name,
                    location=received_cell.coordinate,
                    expected=_serialisable_value(sent_value),
                    received=_serialisable_value(received_value),
                    dependencies=(
                        graph.impact_summary(
                            sheet_name, sent_cell.coordinate, max_examples=10
                        )
                        if sent_formula
                        else graph.impact_for_cells([], max_examples=10)
                    ),
                    recommendation="Restaurer la formule depuis le modèle envoyé et vérifier ses sources.",
                )
                result.anomalies.append(ref_anomaly)
            if received_formula and not sent_formula:
                result.metrics.formulas_added += 1
                if ref_anomaly is not None:
                    ref_anomaly.confirmed_impacts.append(
                        "Une formule a été ajoutée à cet emplacement non prévu."
                    )
                else:
                    result.anomalies.append(
                        Anomaly(
                            code="FORMULA_ADDED",
                            severity=Severity.ERROR,
                            title="Formule ajoutée à un emplacement non prévu",
                            sheet=sheet_name,
                            location=received_cell.coordinate,
                            expected=_serialisable_value(sent_value),
                            received=_serialisable_value(received_value),
                            recommendation=(
                                "Vérifier cette nouvelle logique et restaurer l'état du modèle "
                                "si elle n'a pas été autorisée."
                            ),
                        )
                    )
                continue
            if not sent_formula:
                continue
            if not received_formula:
                if received_value in (None, ""):
                    result.metrics.formulas_deleted += 1
                    code, title = "FORMULA_DELETED", "Formule supprimée"
                else:
                    result.metrics.formulas_replaced_by_values += 1
                    code, title = "FORMULA_REPLACED", "Formule remplacée par une valeur"
                if ref_anomaly is None:
                    result.anomalies.append(
                        Anomaly(
                            code=code,
                            severity=Severity.ERROR,
                            title=title,
                            sheet=sheet_name,
                            location=sent_cell.coordinate,
                            expected=_serialisable_value(sent_value),
                            received=_serialisable_value(received_value),
                            dependencies=graph.impact_summary(
                                sheet_name, sent_cell.coordinate, max_examples=10
                            ),
                            recommendation="Restaurer la formule depuis le modèle envoyé.",
                        )
                    )
                else:
                    ref_anomaly.confirmed_impacts.append(
                        "La formule du modèle a été remplacée par une valeur d'erreur."
                    )
            elif normalise_formula(sent_value) != normalise_formula(received_value):
                result.metrics.formulas_modified += 1
                explained_translation = bool(
                    kpi_context
                    and _formula_change_explained_by_kpi_mapping(
                        sent_value, received_value, kpi_context
                    )
                )
                if explained_translation:
                    structural_root = next(
                        (
                            anomaly
                            for anomaly in result.anomalies
                            if anomaly.code.startswith("KPI_")
                            and ("ADDED" in anomaly.code or "DELETED" in anomaly.code)
                        ),
                        None,
                    )
                    if structural_root is not None:
                        structural_root.confirmed_impacts.append(
                            f"Formule ajustée à la nouvelle position dans {sheet_name}!{sent_cell.coordinate}."
                        )
                elif ref_anomaly is None:
                    result.anomalies.append(
                        Anomaly(
                            code="FORMULA_MODIFIED",
                            severity=Severity.ERROR,
                            title="Formule modifiée",
                            sheet=sheet_name,
                            location=sent_cell.coordinate,
                            expected=_serialisable_value(sent_value),
                            received=_serialisable_value(received_value),
                            dependencies=graph.impact_summary(
                                sheet_name, sent_cell.coordinate, max_examples=10
                            ),
                            recommendation="Comparer avec le modèle et restaurer la logique attendue.",
                        )
                    )
                else:
                    ref_anomaly.confirmed_impacts.append(
                        "La formule du modèle a été matériellement modifiée."
                    )
    _deduplicate_formula_effects(result, kpi_context, graph)
    _deduplicate_external_link_effects(result)


def _deduplicate_formula_effects(
    result: CountryResult,
    kpi_context: dict[str, Any] | None,
    graph: FormulaDependencyGraph,
) -> None:
    if not kpi_context or not kpi_context.get("structural_change"):
        return
    structural = [
        a
        for a in result.anomalies
        if a.code.startswith("KPI_") and ("ADDED" in a.code or "DELETED" in a.code)
    ]
    effects = [
        a
        for a in result.anomalies
        if a.code
        in {"REF_ERROR", "FORMULA_DELETED", "FORMULA_REPLACED", "FORMULA_MODIFIED"}
    ]
    if not structural or not effects:
        return
    root_by_formula_cell: dict[tuple[str, str], Anomaly] = {}
    for root, sources in kpi_context.get("structural_groups", []):
        for source in sources:
            for dependent in graph.direct_dependents(source):
                root_by_formula_cell.setdefault(
                    (dependent.sheet, dependent.coordinate), root
                )
    if not root_by_formula_cell:
        return
    # Un effet n'est absorbé que si la formule du modèle dépendait directement
    # de la ligne/colonne supprimée. Une erreur ailleurs reste une racine séparée.
    absorbed: set[int] = set()
    for effect in effects:
        target = root_by_formula_cell.get((effect.sheet, effect.location))
        if target is not None:
            text = f"{effect.title} dans {effect.sheet}!{effect.location}"
            if text not in target.confirmed_impacts:
                target.confirmed_impacts.append(text)
            absorbed.add(id(effect))
    result.anomalies = [a for a in result.anomalies if id(a) not in absorbed]


def _compare_defined_names(
    sent_wb: Any, received_wb: Any, result: CountryResult
) -> None:
    def normalised_inventory(
        wb: Any,
    ) -> dict[tuple[str, str], tuple[str | None, str, str]]:
        return {
            ((scope or "").casefold(), name.casefold()): (scope, name, target)
            for (scope, name), target in _defined_name_inventory(wb).items()
        }

    sent = normalised_inventory(sent_wb)
    received = normalised_inventory(received_wb)
    for key in sorted(
        sent.keys() | received.keys(),
        key=lambda item: (item[0], item[1]),
    ):
        sent_record = sent.get(key)
        received_record = received.get(key)
        sent_target = sent_record[2] if sent_record else None
        received_target = received_record[2] if received_record else None
        if sent_target == received_target:
            continue
        scope, name, _ = received_record or sent_record or (None, key[1], "")
        if (
            received_target
            and "#REF!" in received_target.upper()
            and not (sent_target and "#REF!" in sent_target.upper())
        ):
            result.metrics.ref_errors += 1
        result.anomalies.append(
            Anomaly(
                code="DEFINED_NAME_CHANGED",
                severity=Severity.ERROR,
                title="Nom défini supprimé, ajouté ou modifié",
                sheet=scope,
                location=name,
                expected=sent_target,
                received=received_target,
                recommendation="Restaurer le nom défini et sa cible depuis le modèle envoyé.",
            )
        )


def _defined_name_inventory(wb: Any) -> dict[tuple[str | None, str], str]:
    inventory: dict[tuple[str | None, str], str] = {}
    for name, item in wb.defined_names.items():
        if str(name).startswith("_xlnm."):
            continue
        scope = None
        local_sheet_id = getattr(item, "localSheetId", None)
        if local_sheet_id is not None and 0 <= local_sheet_id < len(wb.sheetnames):
            scope = wb.sheetnames[local_sheet_id]
        inventory[(scope, str(name))] = str(getattr(item, "attr_text", ""))
    for ws in wb.worksheets:
        for name, item in getattr(ws, "defined_names", {}).items():
            if not str(name).startswith("_xlnm."):
                inventory[(ws.title, str(name))] = str(getattr(item, "attr_text", ""))
    return inventory


def _compare_tables(
    sent_wb: Any, received_wb: Any, result: CountryResult, suppressed_sheets: set[str]
) -> None:
    def inventory(wb: Any) -> dict[tuple[str, str], tuple[str, tuple[str, ...]]]:
        output = {}
        for ws in wb.worksheets:
            for table in ws.tables.values():
                name = str(table.displayName or table.name)
                columns = tuple(column.name for column in table.tableColumns)
                output[(ws.title, name)] = (table.ref, columns)
        return output

    sent, received = inventory(sent_wb), inventory(received_wb)
    for key in sorted(sent.keys() | received.keys()):
        if key[0] in suppressed_sheets or sent.get(key) == received.get(key):
            continue
        result.anomalies.append(
            Anomaly(
                code="TABLE_CHANGED",
                severity=Severity.ERROR,
                title="Structure de tableau Excel modifiée",
                sheet=key[0],
                location=key[1],
                expected=sent.get(key),
                received=received.get(key),
                recommendation="Restaurer la table, sa plage et ses colonnes depuis le modèle.",
            )
        )


def _deduplicate_table_structure_effects(result: CountryResult) -> None:
    structural = [
        anomaly
        for anomaly in result.anomalies
        if anomaly.code
        in {
            "KPI_ROW_ADDED",
            "KPI_ROW_DELETED",
            "KPI_COLUMN_ADDED",
            "KPI_COLUMN_DELETED",
        }
    ]
    table_changes = [
        anomaly for anomaly in result.anomalies if anomaly.code == "TABLE_CHANGED"
    ]
    if not structural or not table_changes:
        return
    absorbed: set[int] = set()
    for table_change in table_changes:
        root = next(
            (item for item in structural if item.sheet == table_change.sheet), None
        )
        if root is None:
            continue
        root.confirmed_impacts.append(
            f"Plage ou colonnes de la table {table_change.location} ajustées."
        )
        absorbed.add(id(table_change))
    result.anomalies = [
        anomaly for anomaly in result.anomalies if id(anomaly) not in absorbed
    ]


def _group_similar_anomalies(result: CountryResult, threshold: int = 25) -> None:
    """Résume les grandes séries homogènes sans perdre les métriques."""

    groups: dict[tuple[str, str | None], list[Anomaly]] = defaultdict(list)
    for anomaly in result.anomalies:
        if anomaly.code in {
            "FORMULA_ADDED",
            "FORMULA_DELETED",
            "FORMULA_REPLACED",
            "FORMULA_MODIFIED",
            "PREFILLED_KPI_CHANGED",
            "PREFILLED_KPI_DELETED",
        }:
            groups[(anomaly.code, anomaly.sheet)].append(anomaly)
    absorbed: set[int] = set()
    additions: list[Anomaly] = []
    for (code, sheet), anomalies in groups.items():
        if len(anomalies) < threshold:
            continue
        anomalies.sort(key=Anomaly.sort_key)
        example = anomalies[0]
        locations = [item.location for item in anomalies if item.location]
        affected_sheets = sorted(
            {
                affected_sheet
                for item in anomalies
                for affected_sheet in item.dependencies.affected_sheets
            },
            key=str.casefold,
        )
        direct = sum(item.dependencies.direct_formula_count for item in anomalies)
        indirect = sum(item.dependencies.indirect_formula_count for item in anomalies)
        additions.append(
            Anomaly(
                code=code,
                severity=example.severity,
                title=f"{example.title} ({len(anomalies)} cellules)",
                sheet=sheet,
                location=f"{locations[0]} … {locations[-1]}" if locations else None,
                expected="Plusieurs valeurs/formules — voir les exemples techniques",
                received="Plusieurs valeurs/formules — voir les exemples techniques",
                confirmed_impacts=[
                    f"{len(anomalies)} cellules concernées sur la feuille {sheet}."
                ],
                dependencies=DependencySummary(
                    direct_formula_count=direct,
                    indirect_formula_count=indirect,
                    affected_sheets=affected_sheets,
                    example_cells=[
                        cell
                        for item in anomalies
                        for cell in item.dependencies.example_cells
                    ][:20],
                    truncated=True,
                ),
                recommendation=example.recommendation,
                details={
                    "count": len(anomalies),
                    "examples": [
                        {
                            "location": item.location,
                            "expected": _serialisable_value(item.expected),
                            "received": _serialisable_value(item.received),
                        }
                        for item in anomalies[:10]
                    ],
                },
            )
        )
        absorbed.update(id(item) for item in anomalies)
    if additions:
        result.anomalies = [
            anomaly for anomaly in result.anomalies if id(anomaly) not in absorbed
        ] + additions


def _compare_external_references(
    sent_wb: Any,
    received_wb: Any,
    result: CountryResult,
    *,
    sent_path: Path,
    received_path: Path,
) -> None:
    def formula_inventory(wb: Any) -> dict[str, list[str]]:
        refs: dict[str, list[str]] = defaultdict(list)
        for ws in wb.worksheets:
            for cell in _materialised_cells(ws):
                if not contains_external_reference(cell.value):
                    continue
                try:
                    tokens = Tokenizer(str(cell.value)).items
                except Exception:
                    tokens = []
                targets: set[str] = set()
                for token in tokens:
                    if token.type != "OPERAND" or token.subtype != "RANGE":
                        continue
                    value = token.value.lstrip("'")
                    match = re.search(
                        r"\[([^\[\]]+\.(?:xlsx|xlsm|xlsb|xls|xlam))\]",
                        value,
                        re.IGNORECASE,
                    )
                    if match:
                        targets.add(match.group(1))
                for target in targets:
                    refs[target].append(f"{ws.title}!{cell.coordinate}: {cell.value}")
        return refs

    sent_formula_refs = formula_inventory(sent_wb)
    received_formula_refs = formula_inventory(received_wb)
    sent_ooxml = inspect_external_links(sent_path)
    received_ooxml = inspect_external_links(received_path)
    sent_targets = set(sent_formula_refs) | set(sent_ooxml["workbooks"])
    received_targets = set(received_formula_refs) | set(received_ooxml["workbooks"])
    sent_folded = {target.casefold() for target in sent_targets}
    additions = sorted(
        (target for target in received_targets if target.casefold() not in sent_folded),
        key=str.casefold,
    )
    result.metrics.unexpected_external_links = len(additions)
    for target in additions:
        formula_refs = received_formula_refs.get(target, [])
        if formula_refs:
            sheet_location, _ = formula_refs[0].split(": ", 1)
            sheet, location = sheet_location.rsplit("!", 1)
        else:
            sheet = location = None
        result.anomalies.append(
            Anomaly(
                code="EXTERNAL_LINK_ADDED",
                severity=Severity.ERROR,
                title="Lien vers un classeur externe ajouté",
                sheet=sheet,
                location=location,
                expected="Cible externe absente du modèle envoyé",
                received=target,
                confirmed_impacts=[
                    f"Formule externe détectée : {item}" for item in formula_refs[:10]
                ],
                recommendation="Supprimer le lien externe ou confirmer explicitement sa source.",
                details={"target": target, "formula_references": formula_refs},
            )
        )


def _deduplicate_external_link_effects(result: CountryResult) -> None:
    external_locations = {
        (anomaly.sheet, anomaly.location): anomaly
        for anomaly in result.anomalies
        if anomaly.code == "EXTERNAL_LINK_ADDED" and anomaly.sheet and anomaly.location
    }
    if not external_locations:
        return
    absorbed: set[int] = set()
    for anomaly in result.anomalies:
        target = external_locations.get((anomaly.sheet, anomaly.location))
        if target is None or anomaly.code not in {
            "FORMULA_ADDED",
            "FORMULA_MODIFIED",
            "FORMULA_REPLACED",
        }:
            continue
        target.confirmed_impacts.append(
            f"{anomaly.title} au même emplacement ({anomaly.sheet}!{anomaly.location})."
        )
        absorbed.add(id(anomaly))
    result.anomalies = [
        anomaly for anomaly in result.anomalies if id(anomaly) not in absorbed
    ]


def _mapped_cell_pairs(
    sent_ws: Any, received_ws: Any, context: dict[str, Any]
) -> Iterator[tuple[Any, Any]]:
    yielded_sent: set[str] = set()
    yielded_received: set[str] = set()
    for sent_row, received_row in context["row_mapping"].items():
        for sent_column, received_column in context["column_mapping"].items():
            sent_cell = sent_ws.cell(sent_row, sent_column)
            received_cell = received_ws.cell(received_row, received_column)
            yielded_sent.add(sent_cell.coordinate)
            yielded_received.add(received_cell.coordinate)
            yield sent_cell, received_cell
    # Les formules/nouvelles erreurs en dehors du corps tabulaire (bandeau,
    # total, zone d'aide) doivent aussi être validées à coordonnée constante.
    for sent_cell, received_cell in _same_coordinate_pairs(sent_ws, received_ws):
        if (
            sent_cell.coordinate not in yielded_sent
            and received_cell.coordinate not in yielded_received
        ):
            yield sent_cell, received_cell
            yielded_received.add(received_cell.coordinate)
    for received_cell in _materialised_cells(received_ws):
        if (
            _cell_has_ref_error(received_cell)
            and received_cell.coordinate not in yielded_received
        ):
            yield sent_ws[received_cell.coordinate], received_cell


def _same_coordinate_pairs(sent_ws: Any, received_ws: Any) -> Iterator[tuple[Any, Any]]:
    coordinates = {
        cell.coordinate
        for cell in _materialised_cells(sent_ws)
        if is_formula(cell.value)
    }
    coordinates.update(
        cell.coordinate
        for cell in _materialised_cells(received_ws)
        if _cell_has_ref_error(cell) or is_formula(cell.value)
    )
    for coordinate in sorted(coordinates, key=_coordinate_sort_key):
        yield sent_ws[coordinate], received_ws[coordinate]


def _materialised_cells(ws: Any) -> Iterable[Any]:
    cells = getattr(ws, "_cells", None)
    if isinstance(cells, dict):
        return cells.values()
    return (cell for row in ws.iter_rows() for cell in row if cell.value is not None)


def _cell_has_ref_error(cell: Any) -> bool:
    """Distingue une vraie erreur Excel d'un simple texte contenant #REF!."""

    if is_formula(cell.value):
        return contains_ref_error(cell.value)
    return (
        getattr(cell, "data_type", None) == "e" and str(cell.value).upper() == "#REF!"
    )


def _formula_change_explained_by_kpi_mapping(
    sent_formula: Any,
    received_formula: Any,
    context: dict[str, Any],
) -> bool:
    if not (is_formula(sent_formula) and is_formula(received_formula)):
        return False
    raw_sheet_name = str(context["sheet"])
    quoted_sheet_name = raw_sheet_name.replace("'", "''")
    unquoted_pattern = re.escape(raw_sheet_name)
    quoted_pattern = re.escape(quoted_sheet_name)
    reference_pattern = re.compile(
        rf"(?P<prefix>(?:'{quoted_pattern}'|{unquoted_pattern})!)"
        r"(?P<first>\$?[A-Z]{1,3}\$?[1-9][0-9]*)"
        r"(?::(?P<second>\$?[A-Z]{1,3}\$?[1-9][0-9]*))?",
        re.IGNORECASE,
    )
    received_to_sent_rows = context.get("received_to_sent_rows", {})
    received_to_sent_columns = context.get("received_to_sent_columns", {})

    def translate_coordinate(coordinate: str, received: bool) -> str:
        coordinate_match = re.fullmatch(
            r"(?P<colabs>\$?)(?P<col>[A-Z]{1,3})(?P<rowabs>\$?)(?P<row>[1-9][0-9]*)",
            coordinate,
            re.IGNORECASE,
        )
        assert coordinate_match is not None
        column = _column_index(coordinate_match.group("col"))
        row = int(coordinate_match.group("row"))
        if received:
            column = received_to_sent_columns.get(column, column)
            row = received_to_sent_rows.get(row, row)
        return (
            f"{coordinate_match.group('colabs')}{get_column_letter(column)}"
            f"{coordinate_match.group('rowabs')}{row}"
        )

    def canonicalise_range(value: str, received: bool) -> str:
        def replace(match: re.Match[str]) -> str:
            first = translate_coordinate(match.group("first"), received)
            second = match.group("second")
            suffix = f":{translate_coordinate(second, received)}" if second else ""
            return f"'{context['sheet']}'!{first}{suffix}"

        return reference_pattern.sub(replace, value)

    def canonicalise_formula_tokens(formula: Any, received: bool) -> str:
        parts: list[str] = []
        for token in Tokenizer(str(formula)).items:
            if token.type == "OPERAND" and token.subtype == "RANGE":
                parts.append(canonicalise_range(token.value, received))
            else:
                parts.append(token.value)
        return "=" + "".join(parts)

    sent_canonical = canonicalise_formula_tokens(sent_formula, False)
    received_canonical = canonicalise_formula_tokens(received_formula, True)
    return normalise_formula(sent_canonical) == normalise_formula(received_canonical)


def _column_index(letters: str) -> int:
    value = 0
    for character in letters.upper():
        value = value * 26 + ord(character) - 64
    return value


def _coordinate_sort_key(coordinate: str) -> tuple[int, int]:
    match = re.fullmatch(r"([A-Za-z]+)([1-9][0-9]*)", coordinate)
    if match is None:
        return (2**31 - 1, 2**31 - 1)
    column = 0
    for character in match.group(1).upper():
        column = column * 26 + ord(character) - 64
    return int(match.group(2)), column


def _contiguous_blocks(items: Sequence[AxisItem]) -> list[list[AxisItem]]:
    if not items:
        return []
    ordered = sorted(items, key=lambda item: item.index)
    blocks = [[ordered[0]]]
    for item in ordered[1:]:
        if item.index == blocks[-1][-1].index + 1:
            blocks[-1].append(item)
        else:
            blocks.append([item])
    return blocks


def _normalise_text(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _is_expected_input(value: Any) -> bool:
    return _is_number(value) and float(value) == 0.0


def _is_completed_input(value: Any) -> bool:
    if value in (None, ""):
        return False
    if is_formula(value):
        return True
    if _is_number(value):
        return float(value) != 0.0
    return True


def _is_business_value(value: Any) -> bool:
    return isinstance(value, (str, int, float, bool)) or hasattr(value, "isoformat")


def _values_equal(left: Any, right: Any) -> bool:
    if _is_number(left) and _is_number(right):
        return float(left) == float(right)
    return left == right


def _serialisable_value(value: Any) -> Any:
    formula_text = getattr(value, "text", None)
    if isinstance(formula_text, str):
        reference = getattr(value, "ref", None)
        return {
            "formula": formula_text,
            "array_range": str(reference) if reference is not None else None,
        }
    if hasattr(value, "isoformat") and not isinstance(value, str):
        return value.isoformat()
    return value


def _row_label(ws: Any, row: int, label_columns: Sequence[int]) -> str:
    values = [
        str(ws.cell(row, column).value)
        for column in label_columns
        if ws.cell(row, column).value not in (None, "")
    ]
    return " / ".join(values) or f"Ligne {row}"


__all__ = [
    "analyse_pair",
    "effective_bounds",
    "AxisAlignment",
    "AxisItem",
    "SheetBounds",
]
