from __future__ import annotations

import json

from openpyxl import Workbook, load_workbook

from pops_validator.engine import run_validation
from pops_validator.reporting import write_reports


def _write_book(path, value=0):
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code KPI", "Valeur"])
    ws.append(["K1", value])
    wb.save(path)
    wb.close()


def test_end_to_end_writes_french_html_and_machine_exports(tmp_path):
    sent = tmp_path / "sent"
    received = tmp_path / "received"
    output = tmp_path / "output"
    sent.mkdir()
    received.mkdir()
    _write_book(sent / "France.xlsx", 0)
    _write_book(received / "France.xlsx", 42)

    result = run_validation(sent, received)
    paths = write_reports(result, output)

    assert result.metrics.ok_countries == 1
    assert set(paths) == {"html", "json", "countries_csv", "anomalies_csv"}
    html = paths["html"].read_text(encoding="utf-8")
    assert '<html lang="fr">' in html
    assert "Rapport de validation POPS" in html
    data = json.loads(paths["json"].read_text(encoding="utf-8"))
    assert data["countries"][0]["country"] == "France"


def test_missing_received_is_not_analysed_and_reduces_compliance(tmp_path):
    sent = tmp_path / "sent"
    received = tmp_path / "received"
    sent.mkdir()
    received.mkdir()
    _write_book(sent / "A.xlsx")
    _write_book(sent / "B.xlsx")
    _write_book(received / "A.xlsx")

    result = run_validation(sent, received)

    assert result.metrics.expected_country_files == 2
    assert result.metrics.matched_files == 1
    assert result.metrics.not_analysed_countries == 1
    assert result.metrics.compliant_percentage == 50.0


def test_sent_filename_collision_is_counted_as_expected(tmp_path):
    import os

    sent = tmp_path / "sent"
    received = tmp_path / "received"
    sent.mkdir()
    received.mkdir()
    _write_book(sent / "Pays.xlsx")
    _write_book(sent / "PAYS.XLSX")
    if len(os.listdir(sent)) < 2:
        # Windows ne permet pas deux entrées ne différant que par la casse.
        return

    result = run_validation(sent, received)

    assert result.metrics.expected_country_files == 2
    assert result.metrics.not_analysed_countries == 1
    assert result.metrics.compliant_percentage == 0.0


def test_ambiguous_pairing_is_not_reported_as_missing_counterpart(tmp_path):
    sent = tmp_path / "sent"
    received = tmp_path / "received"
    sent.mkdir()
    received.mkdir()
    _write_book(sent / "Straße.xlsx")
    _write_book(sent / "STRASSE.xlsx")
    _write_book(received / "strasse.xlsx")

    result = run_validation(sent, received)

    assert result.metrics.expected_country_files == 2
    assert result.metrics.missing_sent_files == 0
    assert result.metrics.missing_received_files == 0
    assert result.metrics.not_analysed_countries == 1
    assert result.countries[0].pairing_ambiguous is True
