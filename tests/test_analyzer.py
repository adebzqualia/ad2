from __future__ import annotations

from copy import copy

from openpyxl import Workbook, load_workbook

from pops_validator.analyzer import analyse_pair, effective_bounds


def _base_workbook(path):
    wb = Workbook()
    kpi = wb.active
    kpi.title = "KPIs"
    kpi.append(["Code KPI", "Libellé", "Historique", "Saisie pays"])
    kpi.append(["K1", "Ventes", 100, 0])
    kpi.append(["K2", "Marge", 0.25, 0])
    calc = wb.create_sheet("Calculs")
    calc["A1"] = "Synthèse"
    calc["B2"] = "='KPIs'!C2*2"
    calc["B3"] = "='KPIs'!D2+1"
    wb.save(path)
    wb.close()


def _copy_workbook(source, destination):
    wb = load_workbook(source)
    wb.save(destination)
    wb.close()


def test_exact_copy_is_ok(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "OK"
    assert result.anomalies == []
    assert result.metrics.expected_kpi_inputs == 2


def test_expected_kpi_completion_is_not_an_anomaly(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["D2"] = 55
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "OK"
    assert result.metrics.completed_kpi_inputs == 1
    assert result.anomalies == []


def test_prefilled_change_is_warning_with_dependencies(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["C2"] = 120
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "WARNING"
    anomaly = next(a for a in result.anomalies if a.code == "PREFILLED_KPI_CHANGED")
    assert anomaly.location == "C2"
    assert anomaly.dependencies.direct_formula_count == 1


def test_formula_replaced_is_error(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["Calculs"]["B2"] = 200
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "ERROR"
    assert result.metrics.formulas_replaced_by_values == 1
    assert any(a.code == "FORMULA_REPLACED" for a in result.anomalies)


def test_formula_deleted_at_edge_of_used_range_is_detected(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    sent_wb = load_workbook(sent)
    sent_wb["Calculs"]["Z50"] = "='KPIs'!C2"
    sent_wb.save(sent)
    sent_wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.formulas_deleted == 1
    assert any(
        a.code == "FORMULA_DELETED" and a.location == "Z50" for a in result.anomalies
    )


def test_plain_text_ref_is_not_an_excel_reference_error(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["Calculs"]["D5"] = "Texte #REF! informatif"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.ref_errors == 0
    assert not any(a.code == "REF_ERROR" for a in result.anomalies)


def test_deleted_kpi_row_is_root_structure_error(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"].delete_rows(2)
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.kpi_rows_deleted == 1
    assert result.metrics.expected_kpi_inputs == 2
    assert any(a.code == "KPI_ROW_DELETED" for a in result.anomalies)


def test_effective_bounds_ignores_formatting_far_away():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["Z999"].font = copy(ws["A1"].font)

    bounds = effective_bounds(ws)

    assert bounds.max_row == 1
    assert bounds.max_column == 1


def test_blank_header_column_can_receive_expected_input_without_structure_error(
    tmp_path,
):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    wb = load_workbook(sent)
    wb["KPIs"]["D1"] = None
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["D2"] = 42
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "OK"
    assert result.metrics.completed_kpi_inputs == 1
    assert not any("COLUMN" in anomaly.code for anomaly in result.anomalies)


def test_isolated_note_outside_kpi_zone_does_not_expand_structure(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["Z100"] = "Note pays"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "OK"
    assert result.metrics.kpi_rows_added == 0
    assert result.metrics.kpi_columns_added == 0
    assert result.metrics.kpi_received_rows == result.metrics.kpi_sent_rows
    assert result.metrics.kpi_received_columns == result.metrics.kpi_sent_columns


def test_formula_above_kpi_header_is_still_validated(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    wb = load_workbook(sent)
    ws = wb["KPIs"]
    ws.insert_rows(1)
    ws["F1"] = "=1+1"
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["F1"] = None
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.formulas_deleted == 1
    assert any(
        anomaly.code == "FORMULA_DELETED" and anomaly.location == "F1"
        for anomaly in result.anomalies
    )


def test_formula_translation_caused_by_inserted_kpi_row_is_not_separate_root(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code", "Valeur"])
    ws.append(["K1", 0])
    wb.create_sheet("Calculs")["A1"] = "=KPIs!B2"
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"].insert_rows(2)
    wb["KPIs"]["A2"] = "NOUVEAU"
    wb["KPIs"]["B2"] = 0
    wb["Calculs"]["A1"] = "=KPIs!B3"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert [anomaly.code for anomaly in result.anomalies] == ["KPI_ROW_ADDED"]
    assert result.metrics.formulas_modified == 1
    assert any(
        "Formule ajustée" in impact for impact in result.anomalies[0].confirmed_impacts
    )


def test_formula_inside_kpi_body_moved_by_insert_is_compared_once(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code", "Valeur"])
    ws.append(["K1", "=1+1"])
    ws.append(["K2", 0])
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"].insert_rows(2)
    wb["KPIs"]["A2"] = "NOUVEAU"
    wb["KPIs"]["B2"] = 0
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert [anomaly.code for anomaly in result.anomalies] == ["KPI_ROW_ADDED"]
    assert result.metrics.formulas_replaced_by_values == 0


def test_formula_translation_does_not_rewrite_text_literal(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code", "Valeur"])
    ws.append(["K1", 0])
    wb.create_sheet("Calculs")["A1"] = '="KPIs!B2"'
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"].insert_rows(2)
    wb["KPIs"]["A2"] = "NOUVEAU"
    wb["KPIs"]["B2"] = 0
    wb["Calculs"]["A1"] = '="KPIs!B3"'
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert any(anomaly.code == "FORMULA_MODIFIED" for anomaly in result.anomalies)


def test_formula_translation_handles_range_endpoints(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code", "Valeur"])
    ws.append(["K1", 0])
    wb.create_sheet("Calculs")["A1"] = "=SUM(KPIs!B2:B2)"
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"].insert_rows(2)
    wb["KPIs"]["A2"] = "NOUVEAU"
    wb["KPIs"]["B2"] = 0
    wb["Calculs"]["A1"] = "=SUM(KPIs!B3:B3)"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert [anomaly.code for anomaly in result.anomalies] == ["KPI_ROW_ADDED"]


def test_title_above_kpi_grid_does_not_hide_expected_inputs(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws["A1"] = "Rapport POPS"
    ws["A4"] = "Code KPI"
    ws["B4"] = "Valeur"
    ws["A5"] = "K1"
    ws["B5"] = 0
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["B5"] = 42
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "OK"
    assert result.metrics.expected_kpi_inputs == 1
    assert result.metrics.completed_kpi_inputs == 1


def test_blank_kpi_label_row_can_receive_input_without_structure_error(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code KPI", "Valeur"])
    ws.append([None, 0])
    ws.append(["K2", 0])
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"]["B2"] = 42
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.status.value == "OK"
    assert result.metrics.completed_kpi_inputs == 1
    assert not any(anomaly.code.startswith("KPI_ROW_") for anomaly in result.anomalies)


def test_new_ref_error_at_inserted_kpi_coordinate_is_not_hidden(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws.append(["Code", "Valeur"])
    ws.append(["K1", "=1+1"])
    ws.append(["K2", 0])
    wb.save(sent)
    wb.close()
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["KPIs"].insert_rows(2)
    wb["KPIs"]["A2"] = "NOUVEAU"
    wb["KPIs"]["B2"] = "=#REF!"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.ref_errors == 1
    assert any(anomaly.code == "REF_ERROR" for anomaly in result.anomalies)


def test_added_ref_formula_is_counted_as_ref_error_root(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["Calculs"]["E5"] = "=#REF!"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    assert result.metrics.ref_errors == 1
    assert result.metrics.formulas_added == 1
    roots = [a for a in result.anomalies if a.location == "E5"]
    assert [a.code for a in roots] == ["REF_ERROR"]


def test_external_link_target_does_not_confuse_structured_reference(tmp_path):
    sent = tmp_path / "Pays.xlsx"
    received = tmp_path / "received.xlsx"
    _base_workbook(sent)
    _copy_workbook(sent, received)
    wb = load_workbook(received)
    wb["Calculs"]["E5"] = "='[Budget.xlsx]Data'!B1+SUM(LocalT[Amount])"
    wb.save(received)
    wb.close()

    result = analyse_pair(sent, received, country="Pays")

    external = [a for a in result.anomalies if a.code == "EXTERNAL_LINK_ADDED"]
    assert len(external) == 1
    assert external[0].received == "Budget.xlsx"
    assert not any(a.received == "Amount" for a in result.anomalies)
    assert not any(
        a.code == "FORMULA_ADDED" and a.location == "E5" for a in result.anomalies
    )
