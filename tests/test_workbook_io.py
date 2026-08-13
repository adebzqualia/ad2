from __future__ import annotations

import hashlib
import json
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.worksheet.table import Table
from openpyxl.workbook.defined_name import DefinedName

from pops_validator.workbook_io import (
    discover_xlsx_files,
    effective_bounds,
    inspect_external_links,
    inventory_workbook,
    load_workbook_for_analysis,
    match_workbooks,
)


def _touch(path: Path, content: bytes = b"test") -> None:
    path.write_bytes(content)


def test_discovery_is_portable_serialisable_and_reports_casefold_collisions(
    tmp_path: Path,
) -> None:
    directory = tmp_path / "sent"
    directory.mkdir()
    _touch(directory / "France.XLSX")
    _touch(directory / "~$France.xlsx")
    _touch(directory / "notes.txt")
    # Ces noms sont distincts sur NTFS et POSIX, mais identiques avec casefold.
    _touch(directory / "Straße.xlsx")
    _touch(directory / "STRASSE.XLSX")

    result = discover_xlsx_files(directory)

    assert set(result["files"]) == {"france.xlsx"}
    assert Path(result["files"]["france.xlsx"]).name == "France.XLSX"
    assert set(result["collisions"]) == {"strasse.xlsx"}
    assert {Path(path).name for path in result["collisions"]["strasse.xlsx"]} == {
        "Straße.xlsx",
        "STRASSE.XLSX",
    }
    assert [Path(path).name for path in result["ignored_temporary_files"]] == [
        "~$France.xlsx"
    ]
    json.dumps(result)


def test_matching_uses_casefold_and_never_guesses_through_a_collision(
    tmp_path: Path,
) -> None:
    sent = tmp_path / "sent"
    received = tmp_path / "received"
    sent.mkdir()
    received.mkdir()
    _touch(sent / "France.XLSX")
    _touch(received / "france.xlsx")
    _touch(sent / "Absent.xlsx")
    _touch(received / "Nouveau.XLSX")
    _touch(sent / "Straße.xlsx")
    _touch(sent / "STRASSE.XLSX")
    _touch(received / "strasse.xlsx")

    result = match_workbooks(sent, received)

    assert [item["key"] for item in result["matched"]] == ["france.xlsx"]
    assert result["matched"][0]["country"] == "France"
    assert Path(result["matched"][0]["sent_path"]).name == "France.XLSX"
    assert Path(result["matched"][0]["received_path"]).name == "france.xlsx"
    assert [item["key"] for item in result["missing_received"]] == ["absent.xlsx"]
    assert [item["key"] for item in result["missing_sent"]] == ["nouveau.xlsx"]
    assert [item["key"] for item in result["collisions"]] == ["strasse.xlsx"]
    assert result["collisions"][0]["received_path"].endswith("strasse.xlsx")
    assert all(item["key"] != "strasse.xlsx" for item in result["matched"])
    json.dumps(result)


def test_analysis_loader_keeps_formulas_and_does_not_rewrite_source(
    tmp_path: Path,
) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "=1+1"
    workbook.save(source)
    before = hashlib.sha256(source.read_bytes()).digest()

    loaded = load_workbook_for_analysis(source)
    try:
        assert loaded.read_only is False
        assert loaded.data_only is False
        assert loaded[loaded.sheetnames[0]]["A1"].value == "=1+1"
    finally:
        loaded.close()

    assert hashlib.sha256(source.read_bytes()).digest() == before


def test_effective_bounds_ignores_phantom_formatting_and_keeps_excel_objects() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["B2"] = 0
    worksheet["D5"] = "=B2+1"
    worksheet["A7"].comment = Comment("A verifier", "POPS")
    worksheet["H9"].hyperlink = "https://example.test"
    worksheet.add_table(Table(displayName="TableauKPI", ref="K10:M12"))
    worksheet.merge_cells("P20:R22")
    # Cette cellule pousse max_row/max_column aux limites Excel, mais son style
    # seul ne doit pas modifier les bornes utiles.
    worksheet["XFD1048576"].fill = PatternFill("solid", fgColor="FFFF00")

    assert worksheet.max_row == 1_048_576
    assert worksheet.max_column == 16_384
    assert effective_bounds(worksheet) == (1, 2, 18, 22)


def test_effective_bounds_returns_none_for_a_sheet_with_only_formatting() -> None:
    worksheet = Workbook().active
    worksheet["Z999"].fill = PatternFill("solid", fgColor="FFFF00")

    assert effective_bounds(worksheet) is None


def _make_external_link_package(path: Path) -> None:
    workbook_xml = """\
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Calcul" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    workbook_rels = """\
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1"
   Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
   Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2"
   Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
   Target="externalLinks/externalLink1.xml"/>
</Relationships>"""
    worksheet_xml = """\
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="3"><c r="C3"><f>'[Budget.xlsx]KPIs'!A1</f></c></row></sheetData>
</worksheet>"""
    external_link_xml = """\
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1">
    <sheetNames><sheetName val="KPIs"/></sheetNames>
    <definedNames><definedName name="Montant" refersTo="KPIs!$A$1"/></definedNames>
  </externalBook>
</externalLink>"""
    external_link_rels = """\
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1"
   Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
   Target="file:///C:/Exports/Budget.xlsx" TargetMode="External"/>
</Relationships>"""
    with ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook_xml)
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        archive.writestr("xl/worksheets/sheet1.xml", worksheet_xml)
        archive.writestr("xl/externalLinks/externalLink1.xml", external_link_xml)
        archive.writestr(
            "xl/externalLinks/_rels/externalLink1.xml.rels",
            external_link_rels,
        )


def test_external_link_inventory_reads_ooxml_relationships_and_formulas(
    tmp_path: Path,
) -> None:
    source = tmp_path / "external.xlsx"
    _make_external_link_package(source)
    before = hashlib.sha256(source.read_bytes()).digest()

    result = inspect_external_links(source)

    assert result["has_external_links"] is True
    assert result["workbooks"] == ["Budget.xlsx"]
    assert {item["type"].rsplit("/", 1)[-1] for item in result["relationships"]} == {
        "externalLink",
        "externalLinkPath",
    }
    assert result["external_link_parts"][0]["sheet_names"] == ["KPIs"]
    assert result["external_link_parts"][0]["defined_names"] == [
        {"name": "Montant", "refers_to": "KPIs!$A$1"}
    ]
    assert result["formula_references"] == [
        {
            "sheet": "Calcul",
            "cell": "C3",
            "formula": "='[Budget.xlsx]KPIs'!A1",
            "workbooks": ["Budget.xlsx"],
            "part": "xl/worksheets/sheet1.xml",
        }
    ]
    assert result["parse_errors"] == []
    assert hashlib.sha256(source.read_bytes()).digest() == before
    json.dumps(result)


def test_workbook_inventory_lists_sheets_tables_and_defined_names() -> None:
    workbook = Workbook()
    data = workbook.active
    data.title = "Data"
    data.append(["Code", "Valeur"])
    data.append(["FR", 42])
    data.add_table(Table(displayName="Donnees", ref="A1:B2"))
    hidden = workbook.create_sheet("Calcul")
    hidden.sheet_state = "hidden"
    workbook.defined_names.add(DefinedName("GlobalValeur", attr_text="Data!$B$2"))
    data.defined_names.add(
        DefinedName("LocalCode", attr_text="Data!$A$2", localSheetId=0)
    )

    result = inventory_workbook(workbook)

    assert result["sheet_names"] == ["Data", "Calcul"]
    assert result["sheets"][0]["effective_bounds"] == [1, 1, 2, 2]
    assert result["sheets"][1]["state"] == "hidden"
    assert result["tables"] == [
        {
            "sheet": "Data",
            "name": "Donnees",
            "display_name": "Donnees",
            "ref": "A1:B2",
        }
    ]
    assert {(item["scope"], item["name"]) for item in result["defined_names"]} == {
        (None, "GlobalValeur"),
        ("Data", "LocalCode"),
    }
    json.dumps(result)
