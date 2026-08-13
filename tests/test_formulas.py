from __future__ import annotations

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table
import pytest

from pops_validator.formulas import (
    CellReference,
    FormulaDependencyGraph,
    contains_external_reference,
    contains_ref_error,
    extract_references,
    is_formula,
    normalise_formula,
)


def test_formula_detection_and_normalisation() -> None:
    assert is_formula("=SUM(A1:A2)")
    assert not is_formula(" SUM(A1:A2)")
    assert not is_formula("=\u00a0"[:1])
    assert not is_formula(12)

    left = '= sum(A1, "Texte MiXe") '
    right = '=SUM( A1 ,"Texte MiXe")'
    assert normalise_formula(left) == normalise_formula(right)
    assert normalise_formula(left) == '=SUM(A1,"Texte MiXe")'
    assert normalise_formula("=A:A 1:1") == "=A:A 1:1"
    assert normalise_formula(None) is None
    assert normalise_formula(" valeur ") == "valeur"


def test_openpyxl_array_formula_is_supported() -> None:
    formula = ArrayFormula(ref="A1:A2", text="=SUM(B1:B2)")
    assert is_formula(formula)
    assert normalise_formula(formula) == "=SUM(B1:B2)"
    assert extract_references(formula, "Calcul") == {
        CellReference("Calcul", "B1"),
        CellReference("Calcul", "B2"),
    }


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("=#REF!", True),
        ("=SUM(Sheet1!#ref!, A1)", True),
        ('="texte #REF!"', False),
        ("=IFERROR(A1, 0)", False),
        ("#REF!", True),
    ],
)
def test_ref_error_detection_ignores_text_literals(value: str, expected: bool) -> None:
    assert contains_ref_error(value) is expected


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("='[Budget.xlsx]KPIs'!A1", True),
        ("='C:\\Exports\\[Budget.xlsx]KPIs'!$A$1", True),
        ("=[Budget.xlsx]GlobalName", True),
        ("=Tableau[Montant]", False),
        ('="[Budget.xlsx]KPIs!A1"', False),
        ("='Feuille locale'!A1", False),
    ],
)
def test_external_reference_detection(formula: str, expected: bool) -> None:
    assert contains_external_reference(formula) is expected


def test_extracts_relative_absolute_cross_sheet_and_quoted_references() -> None:
    wb = Workbook()
    wb.active.title = "KPIs"
    wb.create_sheet("Calcul annuel")
    wb.create_sheet("O'Brien")

    references = extract_references(
        "=SUM($A$1, B2:C3, 'Calcul annuel'!$D$4, 'O''Brien'!E5)",
        "KPIs",
        wb,
    )

    assert references == {
        CellReference("KPIs", "A1"),
        CellReference("KPIs", "B2"),
        CellReference("KPIs", "C2"),
        CellReference("KPIs", "B3"),
        CellReference("KPIs", "C3"),
        CellReference("Calcul annuel", "D4"),
        CellReference("O'Brien", "E5"),
    }


def test_resolves_simple_global_defined_ranges() -> None:
    wb = Workbook()
    wb.active.title = "KPIs"
    wb.create_sheet("Data Source")
    wb.defined_names.add(DefinedName("SourceKPI", attr_text="'Data Source'!$B$2:$B$3"))

    assert extract_references("=SUM(sourcekpi)", "KPIs", wb) == {
        CellReference("Data Source", "B2"),
        CellReference("Data Source", "B3"),
    }


def test_range_extraction_is_bounded() -> None:
    references = extract_references("=SUM(A:A)", "KPIs", max_range_cells=3)
    assert references == {
        CellReference("KPIs", "A1"),
        CellReference("KPIs", "A2"),
        CellReference("KPIs", "A3"),
    }
    with pytest.raises(ValueError):
        extract_references("=A1", "KPIs", max_range_cells=0)


def _dependency_workbook() -> Workbook:
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    calc = wb.create_sheet("Calc")
    summary = wb.create_sheet("Summary")
    presentation = wb.create_sheet("Vue finale")

    calc["B1"] = "=Data!A1*2"
    calc["D1"] = "=SUM(Data!A1:A3)"
    summary["C1"] = "=Calc!B1+1"
    presentation["A1"] = "=Summary!C1"
    return wb


def test_dependency_graph_reports_direct_and_transitive_impact() -> None:
    graph = FormulaDependencyGraph(_dependency_workbook())

    assert graph.formula_count == 4
    assert graph.direct_dependents("Data", "$A$1") == {
        CellReference("Calc", "B1"),
        CellReference("Calc", "D1"),
    }

    impact = graph.impact_summary("Data", "A1")
    assert impact.direct_formula_count == 2
    assert impact.indirect_formula_count == 2
    assert impact.affected_sheets == ["Calc", "Summary", "Vue finale"]
    assert set(impact.example_cells) == {
        "Calc!B1",
        "Calc!D1",
        "Summary!C1",
        "'Vue finale'!A1",
    }
    assert not impact.truncated


def test_dependency_graph_keeps_large_ranges_compact_without_losing_queries() -> None:
    wb = Workbook()
    wb.active.title = "Data"
    calc = wb.create_sheet("Calc")
    calc["A1"] = "=SUM(Data!A:A)"

    graph = FormulaDependencyGraph(wb, max_expanded_range_cells=2)

    assert graph.direct_dependents("Data", "A1048576") == {CellReference("Calc", "A1")}


def test_dependency_graph_resolves_explicit_structured_table_reference() -> None:
    wb = Workbook()
    data = wb.active
    data.title = "KPIs"
    data.append(["Code", "Valeur"])
    data.append(["K1", 10])
    data.append(["K2", 20])
    data.add_table(Table(displayName="KPI_Table", ref="A1:B3"))
    calc = wb.create_sheet("Calculs")
    calc["A1"] = "=SUM(KPI_Table[Valeur])"

    graph = FormulaDependencyGraph(wb)

    assert graph.direct_dependents("KPIs", "B2") == {CellReference("Calculs", "A1")}
    assert graph.direct_dependents("KPIs", "A2") == set()


def test_impact_for_cells_deduplicates_shared_downstream_formulas() -> None:
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    calc = wb.create_sheet("Calc")
    calc["A1"] = "=Data!A1+Data!B1"
    calc["A2"] = "=Calc!A1*2"

    graph = FormulaDependencyGraph(wb)
    impact = graph.impact_for_cells([CellReference("Data", "A1"), ("Data", "B1")])

    assert impact.direct_formula_count == 1
    assert impact.indirect_formula_count == 1


def test_summary_marks_example_or_traversal_truncation() -> None:
    graph = FormulaDependencyGraph(_dependency_workbook())

    examples_limited = graph.impact_summary("Data", "A1", max_examples=1)
    assert examples_limited.truncated
    assert len(examples_limited.example_cells) == 1

    traversal_limited = graph.impact_summary("Data", "A1", max_nodes=2)
    assert traversal_limited.truncated


def test_invalid_coordinates_are_rejected() -> None:
    with pytest.raises(ValueError):
        CellReference("KPIs", "XFE1")
    with pytest.raises(ValueError):
        CellReference("KPIs", "A0")
