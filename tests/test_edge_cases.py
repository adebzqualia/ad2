from __future__ import annotations

from datetime import datetime, timezone
import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table

from pops_validator.analyzer import analyse_pair
from pops_validator.engine import run_validation
from pops_validator.models import Anomaly, CountryResult, RunResult, Severity
from pops_validator.reporting import write_reports


def _write_base_workbook(path: Path) -> None:
    workbook = Workbook()
    kpis = workbook.active
    kpis.title = "KPIs"
    kpis.append(["Code KPI", "Libellé", "Historique", "Saisie pays", "Budget"])
    kpis.append(["K1", "Ventes", 100, 0, 10])
    kpis.append(["K2", "Marge", 0.25, 0, 20])
    kpis.append(["K3", "Effectif", 50, 0, 30])

    calculations = workbook.create_sheet("Calculs")
    calculations["A1"] = "Calculs"
    calculations["B2"] = "='KPIs'!C2*2"
    calculations["B3"] = "='KPIs'!C3*100"
    calculations["B4"] = "='KPIs'!E4+1"
    calculations["D2"] = "Contrôle"

    summary = workbook.create_sheet("Synthèse")
    summary["A1"] = "Synthèse"
    summary["B2"] = "='Calculs'!B2+'Calculs'!B3"

    workbook.save(path)
    workbook.close()


def _copy_workbook(source: Path, destination: Path) -> None:
    workbook = load_workbook(source)
    workbook.save(destination)
    workbook.close()


def _swap_rows(worksheet, first: int, second: int) -> None:
    for column in range(1, worksheet.max_column + 1):
        first_cell = worksheet.cell(first, column)
        second_cell = worksheet.cell(second, column)
        first_cell.value, second_cell.value = second_cell.value, first_cell.value


def _swap_columns(worksheet, first: int, second: int) -> None:
    for row in range(1, worksheet.max_row + 1):
        first_cell = worksheet.cell(row, first)
        second_cell = worksheet.cell(row, second)
        first_cell.value, second_cell.value = second_cell.value, first_cell.value


def test_missing_kpi_sheet_is_a_single_structural_error(tmp_path: Path) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    _copy_workbook(sent, received)

    workbook = load_workbook(received)
    del workbook["KPIs"]
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "ERROR"
    assert [(item.code, item.sheet) for item in result.anomalies] == [
        ("MISSING_SHEET", "KPIs")
    ]


def test_added_sheet_and_changed_sheet_order_are_both_reported(
    tmp_path: Path,
) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    _copy_workbook(sent, received)

    workbook = load_workbook(received)
    workbook.create_sheet("Notes pays")
    workbook.move_sheet(workbook["Calculs"], offset=-1)
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "WARNING"
    assert {item.code for item in result.anomalies} == {
        "SHEET_ADDED",
        "SHEET_ORDER_CHANGED",
    }
    added = next(item for item in result.anomalies if item.code == "SHEET_ADDED")
    assert added.sheet == "Notes pays"


def test_reordered_kpi_rows_and_columns_are_not_misclassified_as_add_delete(
    tmp_path: Path,
) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    _copy_workbook(sent, received)

    workbook = load_workbook(received)
    kpis = workbook["KPIs"]
    _swap_rows(kpis, 2, 4)
    _swap_columns(kpis, 3, 5)
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "WARNING"
    assert {item.code for item in result.anomalies} == {
        "KPI_ROW_REORDERED",
        "KPI_COLUMN_REORDERED",
    }
    assert result.metrics.kpi_rows_added == 0
    assert result.metrics.kpi_rows_deleted == 0
    assert result.metrics.kpi_columns_added == 0
    assert result.metrics.kpi_columns_deleted == 0
    assert result.metrics.modified_prefilled_kpi_values == 0
    assert result.metrics.deleted_prefilled_kpi_values == 0


def test_deleted_modified_and_ref_error_formula_logic_are_distinguished(
    tmp_path: Path,
) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    _copy_workbook(sent, received)

    workbook = load_workbook(received)
    calculations = workbook["Calculs"]
    calculations["B2"] = None
    calculations["B3"] = "='KPIs'!C3*200"
    calculations["D2"] = "#REF!"
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "ERROR"
    assert {(item.code, item.location) for item in result.anomalies} == {
        ("FORMULA_DELETED", "B2"),
        ("FORMULA_MODIFIED", "B3"),
        ("REF_ERROR", "D2"),
    }
    assert result.metrics.formulas_deleted == 1
    assert result.metrics.formulas_modified == 1
    assert result.metrics.ref_errors == 1


def test_changed_defined_name_and_table_are_logic_errors(tmp_path: Path) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)

    workbook = load_workbook(sent)
    data = workbook.create_sheet("Données")
    data.append(["Code", "Montant"])
    data.append(["FR", 10])
    data.append(["DE", 20])
    data.add_table(Table(displayName="TableDonnees", ref="A1:B3"))
    workbook.defined_names.add(DefinedName("HistoriqueVentes", attr_text="'KPIs'!$C$2"))
    workbook.save(sent)
    workbook.close()
    _copy_workbook(sent, received)

    workbook = load_workbook(received)
    workbook.defined_names["HistoriqueVentes"].attr_text = "'KPIs'!$C$3"
    workbook["Données"].tables["TableDonnees"].ref = "A1:B2"
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "ERROR"
    assert {(item.code, item.sheet, item.location) for item in result.anomalies} == {
        ("DEFINED_NAME_CHANGED", None, "HistoriqueVentes"),
        ("TABLE_CHANGED", "Données", "TableDonnees"),
    }


def test_defined_name_case_only_change_is_not_a_logic_change(tmp_path: Path) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    workbook = load_workbook(sent)
    workbook.defined_names.add(DefinedName("SourceKPI", attr_text="'KPIs'!$C$2"))
    workbook.save(sent)
    workbook.close()
    _copy_workbook(sent, received)
    workbook = load_workbook(received)
    item = workbook.defined_names.pop("SourceKPI")
    workbook.defined_names.add(DefinedName("sourcekpi", attr_text=item.attr_text))
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert not any(item.code == "DEFINED_NAME_CHANGED" for item in result.anomalies)


def test_defined_name_new_ref_error_is_counted(tmp_path: Path) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    workbook = load_workbook(sent)
    workbook.defined_names.add(DefinedName("SourceKPI", attr_text="'KPIs'!$C$2"))
    workbook.save(sent)
    workbook.close()
    _copy_workbook(sent, received)
    workbook = load_workbook(received)
    workbook.defined_names["SourceKPI"].attr_text = "#REF!"
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.ref_errors == 1
    assert any(item.code == "DEFINED_NAME_CHANGED" for item in result.anomalies)


def test_corrupt_workbook_is_isolated_and_other_country_is_still_analysed(
    tmp_path: Path,
) -> None:
    sent_directory = tmp_path / "sent"
    received_directory = tmp_path / "received"
    sent_directory.mkdir()
    received_directory.mkdir()

    _write_base_workbook(sent_directory / "Valide.xlsx")
    _copy_workbook(sent_directory / "Valide.xlsx", received_directory / "Valide.xlsx")
    _write_base_workbook(sent_directory / "Corrompu.xlsx")
    (received_directory / "Corrompu.xlsx").write_bytes(
        b"Ceci n'est pas une archive OOXML valide."
    )

    run = run_validation(sent_directory, received_directory)
    countries = {country.country: country for country in run.countries}

    assert set(countries) == {"Corrompu", "Valide"}
    assert countries["Valide"].status.value == "OK"
    assert countries["Valide"].analysis_error is None
    assert countries["Corrompu"].status.value == "ERROR"
    assert countries["Corrompu"].analysis_error
    assert run.metrics.matched_files == 2
    assert run.metrics.ok_countries == 1
    assert run.metrics.error_countries == 1


def test_reports_serialise_datetime_and_non_finite_numbers_as_strict_json(
    tmp_path: Path,
) -> None:
    instant = datetime(2026, 8, 13, 14, 30, tzinfo=timezone.utc)
    country = CountryResult(
        country="Pays",
        file_name="Pays.xlsx",
        sent_path="sent/Pays.xlsx",
        received_path="received/Pays.xlsx",
        anomalies=[
            Anomaly(
                code="SERIALISATION_TEST",
                severity=Severity.WARNING,
                title="Valeurs techniques",
                expected=instant,
                received=float("nan"),
                details={"nested": [instant, float("nan")]},
            )
        ],
    )
    run = RunResult(
        sent_directory="sent",
        received_directory="received",
        kpi_sheet="KPIs",
        countries=[country],
    )
    run.finalise()

    paths = write_reports(run, tmp_path / "output")
    raw_json = paths["json"].read_text(encoding="utf-8")

    def reject_non_standard_number(token: str):
        raise AssertionError(f"Constante JSON non standard: {token}")

    data = json.loads(raw_json, parse_constant=reject_non_standard_number)
    anomaly = data["countries"][0]["anomalies"][0]
    assert anomaly["expected"] == instant.isoformat()
    assert anomaly["received"] is None
    assert anomaly["details"]["nested"] == [instant.isoformat(), None]
    assert all(path.exists() for path in paths.values())


def test_kpi_structure_root_absorbs_ref_and_formula_differences_it_causes(
    tmp_path: Path,
) -> None:
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "Pays_recu.xlsx"
    _write_base_workbook(sent)
    _copy_workbook(sent, received)

    workbook = load_workbook(received)
    workbook["KPIs"].delete_cols(3)
    workbook["Calculs"]["B2"] = "=#REF!"
    workbook.save(received)
    workbook.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.kpi_columns_deleted == 1
    assert result.metrics.ref_errors == 1
    assert [item.code for item in result.anomalies] == ["KPI_COLUMN_DELETED"]
    root = result.anomalies[0]
    assert any(
        "#REF!" in impact and "Calculs!B2" in impact
        for impact in root.confirmed_impacts
    )
