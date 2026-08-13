"""Lecture prudente et inventaire des classeurs POPS.

Ce module regroupe les operations qui touchent aux fichiers Excel.  Il ne
sauvegarde jamais un classeur d'entree : ``openpyxl`` sert a analyser le modele
objet et :mod:`zipfile` a lire les informations OOXML qu'``openpyxl`` ne rend
pas toutes publiques, notamment les liens externes.

Les fonctions de decouverte et d'inventaire renvoient uniquement des types
Python simples (dictionnaires, listes, chaines, nombres et booleens), afin que
leurs resultats puissent etre exportes directement en JSON.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path, PurePosixPath
import posixpath
import re
from typing import Any, Iterable, Mapping
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries


_WORKBOOK_IN_BRACKETS_RE = re.compile(
    r"\[([^\[\]\r\n]+?\.(?:xlsx|xlsm|xlsb|xls|xlam))\]", re.IGNORECASE
)


def discover_xlsx_files(directory: str | Path) -> dict[str, Any]:
    """Decouvre les ``.xlsx`` directement contenus dans *directory*.

    L'extension est comparee sans tenir compte de la casse et les fichiers
    temporaires d'Excel (``~$...``) sont ignores. Les noms sont indexes par
    ``casefold`` pour que la meme logique fonctionne sur un disque Windows ou
    sur un systeme de fichiers sensible a la casse.

    Un nom ambigu n'est jamais choisi arbitrairement : il est retire de
    ``files`` et conserve dans ``collisions``. Le resultat est serialisable.

    Exemple de resultat::

        {
            "directory": "data/sent",
            "files": {"france.xlsx": "data/sent/France.xlsx"},
            "collisions": {"italie.xlsx": [".../Italie.xlsx", ".../ITALIE.XLSX"]},
            "ignored_temporary_files": ["data/sent/~$France.xlsx"],
        }
    """

    root = Path(directory)
    if not root.exists():
        raise FileNotFoundError(f"Repertoire introuvable : {root}")
    if not root.is_dir():
        raise NotADirectoryError(f"Le chemin n'est pas un repertoire : {root}")

    grouped: dict[str, list[Path]] = defaultdict(list)
    temporary: list[Path] = []
    for candidate in root.iterdir():
        if not candidate.is_file() or candidate.suffix.casefold() != ".xlsx":
            continue
        if candidate.name.startswith("~$"):
            temporary.append(candidate)
            continue
        grouped[candidate.name.casefold()].append(candidate)

    files: dict[str, str] = {}
    collisions: dict[str, list[str]] = {}
    for key in sorted(grouped):
        paths = sorted(grouped[key], key=lambda item: (item.name.casefold(), item.name))
        if len(paths) == 1:
            files[key] = str(paths[0])
        else:
            collisions[key] = [str(path) for path in paths]

    return {
        "directory": str(root),
        "files": files,
        "collisions": collisions,
        "ignored_temporary_files": [
            str(path)
            for path in sorted(
                temporary, key=lambda item: (item.name.casefold(), item.name)
            )
        ],
    }


def match_workbooks(
    sent_directory: str | Path, received_directory: str | Path
) -> dict[str, Any]:
    """Apparie les classeurs envoyes et recus par nom de fichier ``casefold``.

    Les entrees dont le nom entre en collision dans l'un des repertoires sont
    exclues de l'appariement et exposees dans la section ``collisions``. Chaque
    entree de ``matched``, ``missing_received`` et ``missing_sent`` conserve le
    nom du fichier/pays et les deux chemins eventuels.
    """

    sent = discover_xlsx_files(sent_directory)
    received = discover_xlsx_files(received_directory)
    sent_files: Mapping[str, str] = sent["files"]
    received_files: Mapping[str, str] = received["files"]
    ambiguous = set(sent["collisions"]) | set(received["collisions"])

    matched: list[dict[str, str | None]] = []
    missing_received: list[dict[str, str | None]] = []
    missing_sent: list[dict[str, str | None]] = []
    for key in sorted(set(sent_files) | set(received_files)):
        if key in ambiguous:
            continue
        sent_path = sent_files.get(key)
        received_path = received_files.get(key)
        preferred_path = sent_path or received_path
        if (
            preferred_path is None
        ):  # defensif, l'union garantit normalement le contraire
            continue
        file_name = Path(preferred_path).name
        record: dict[str, str | None] = {
            "key": key,
            "country": Path(file_name).stem,
            "file_name": file_name,
            "sent_path": sent_path,
            "received_path": received_path,
        }
        if sent_path is not None and received_path is not None:
            matched.append(record)
        elif sent_path is not None:
            missing_received.append(record)
        else:
            missing_sent.append(record)

    collision_records: list[dict[str, Any]] = []
    for key in sorted(ambiguous):
        collision_records.append(
            {
                "key": key,
                "sent_paths": list(sent["collisions"].get(key, ())),
                "received_paths": list(received["collisions"].get(key, ())),
                # Un fichier unique de l'autre cote reste important pour le diagnostic.
                "sent_path": sent_files.get(key),
                "received_path": received_files.get(key),
            }
        )

    return {
        "sent_directory": sent["directory"],
        "received_directory": received["directory"],
        "matched": matched,
        "missing_received": missing_received,
        "missing_sent": missing_sent,
        "collisions": collision_records,
        "ignored_temporary_files": {
            "sent": list(sent["ignored_temporary_files"]),
            "received": list(received["ignored_temporary_files"]),
        },
    }


def load_workbook_for_analysis(path: str | Path):
    """Charge un classeur avec ses formules et liens pour une analyse en lecture.

    ``read_only=False`` est intentionnel : il donne acces aux cellules
    materialisees, commentaires, tables et fusions necessaires a l'analyse.
    La lecture reste *logiquement* read-only car le module n'appelle jamais
    ``Workbook.save``. Le fichier source n'est donc ni normalise ni reecrit.
    """

    return load_workbook(
        filename=Path(path),
        data_only=False,
        read_only=False,
        keep_links=True,
    )


def effective_bounds(worksheet: Any) -> tuple[int, int, int, int] | None:
    """Retourne les bornes utiles ``(min_col, min_row, max_col, max_row)``.

    Contrairement a ``Worksheet.max_row`` et ``max_column``, cette fonction
    ignore les cellules qui n'existent que parce qu'elles ont ete formatees.
    Sont en revanche significatifs :

    * toute valeur, y compris une formule, ``0`` et la chaine vide ;
    * un commentaire ou un hyperlien place sur une cellule vide ;
    * l'etendue d'une table Excel ;
    * l'etendue d'une plage fusionnee.

    ``None`` indique une feuille effectivement vide.
    """

    bounds: list[tuple[int, int, int, int]] = []
    materialised = getattr(worksheet, "_cells", None)
    if isinstance(materialised, dict):
        cells: Iterable[Any] = materialised.values()
    else:  # compatibilite defensive avec une feuille read-only/non standard
        cells = (
            cell
            for row in worksheet.iter_rows()
            for cell in row
            if (
                getattr(cell, "value", None) is not None
                or getattr(cell, "comment", None) is not None
                or getattr(cell, "hyperlink", None) is not None
            )
        )
    for cell in cells:
        if (
            getattr(cell, "value", None) is None
            and getattr(cell, "comment", None) is None
            and getattr(cell, "hyperlink", None) is None
        ):
            continue
        column = getattr(cell, "column", None)
        row = getattr(cell, "row", None)
        if isinstance(column, int) and isinstance(row, int):
            bounds.append((column, row, column, row))

    tables = getattr(worksheet, "tables", None)
    if tables is not None:
        try:
            table_values = tables.values()
        except AttributeError:
            table_values = ()
        for table in table_values:
            parsed = _safe_range_boundaries(getattr(table, "ref", None))
            if parsed is not None:
                bounds.append(parsed)

    merged_cells = getattr(worksheet, "merged_cells", None)
    for merged_range in getattr(merged_cells, "ranges", ()):
        parsed = _safe_range_boundaries(str(merged_range))
        if parsed is not None:
            bounds.append(parsed)

    if not bounds:
        return None
    return (
        min(item[0] for item in bounds),
        min(item[1] for item in bounds),
        max(item[2] for item in bounds),
        max(item[3] for item in bounds),
    )


def inspect_external_links(path: str | Path) -> dict[str, Any]:
    """Inventorie les liens externes directement dans le paquet OOXML.

    La fonction ouvre le ``.xlsx`` comme une archive ZIP, sans passer par une
    sauvegarde ``openpyxl``. Elle conserve les relations ``externalLink`` et
    ``externalLinkPath``, les cibles associees et les formules contenant un nom
    de classeur entre crochets (par exemple ``[Budget.xlsx]``).
    """

    source_path = Path(path)
    relationships: list[dict[str, str | None]] = []
    external_parts: list[dict[str, Any]] = []
    formula_references: list[dict[str, Any]] = []
    parse_errors: list[dict[str, str]] = []
    workbook_names: set[str] = set()

    with ZipFile(source_path, "r") as archive:
        member_names = set(archive.namelist())
        sheet_parts = _worksheet_part_names(archive, parse_errors)

        for member in sorted(member_names):
            if not member.endswith(".rels"):
                continue
            try:
                root = ElementTree.fromstring(archive.read(member))
            except (ElementTree.ParseError, KeyError) as exc:
                parse_errors.append({"part": member, "error": str(exc)})
                continue
            source_part = _relationship_source_part(member)
            for relation in root:
                if _local_name(relation.tag) != "Relationship":
                    continue
                relation_type = relation.attrib.get("Type", "")
                target_mode = relation.attrib.get("TargetMode")
                if not _is_external_link_relationship(
                    source_part, relation_type, target_mode
                ):
                    continue
                target = relation.attrib.get("Target")
                resolved_target = _resolve_relationship_target(source_part, target)
                relationships.append(
                    {
                        "source_part": source_part,
                        "relationship_part": member,
                        "id": relation.attrib.get("Id"),
                        "type": relation_type,
                        "target": target,
                        "target_mode": target_mode,
                        "resolved_target": resolved_target,
                    }
                )
                for match in _WORKBOOK_IN_BRACKETS_RE.finditer(target or ""):
                    workbook_names.add(match.group(1))
                if target:
                    target_name = _workbook_name_from_target(target)
                    if target_name:
                        workbook_names.add(target_name)

        relation_by_source: dict[str, list[dict[str, str | None]]] = defaultdict(list)
        for relationship in relationships:
            relation_by_source[str(relationship["source_part"])].append(relationship)

        for member in sorted(
            name
            for name in member_names
            if name.startswith("xl/externalLinks/")
            and name.endswith(".xml")
            and "/_rels/" not in name
        ):
            detail: dict[str, Any] = {
                "part": member,
                "relationships": relation_by_source.get(member, []),
                "sheet_names": [],
                "defined_names": [],
            }
            try:
                root = ElementTree.fromstring(archive.read(member))
            except (ElementTree.ParseError, KeyError) as exc:
                parse_errors.append({"part": member, "error": str(exc)})
                external_parts.append(detail)
                continue
            for element in root.iter():
                local_name = _local_name(element.tag)
                if local_name == "sheetName" and element.attrib.get("val") is not None:
                    detail["sheet_names"].append(element.attrib["val"])
                elif local_name == "definedName":
                    detail["defined_names"].append(
                        {
                            "name": element.attrib.get("name"),
                            "refers_to": element.attrib.get("refersTo"),
                        }
                    )
            external_parts.append(detail)

        for member, sheet_name in sheet_parts:
            if member not in member_names:
                continue
            try:
                root = ElementTree.fromstring(archive.read(member))
            except (ElementTree.ParseError, KeyError) as exc:
                parse_errors.append({"part": member, "error": str(exc)})
                continue
            for cell in root.iter():
                if _local_name(cell.tag) != "c":
                    continue
                coordinate = cell.attrib.get("r")
                for child in cell:
                    if _local_name(child.tag) != "f" or not child.text:
                        continue
                    names = sorted(
                        {
                            match.group(1)
                            for match in _WORKBOOK_IN_BRACKETS_RE.finditer(child.text)
                        },
                        key=str.casefold,
                    )
                    if not names:
                        continue
                    workbook_names.update(names)
                    formula_references.append(
                        {
                            "sheet": sheet_name,
                            "cell": coordinate,
                            "formula": "=" + child.text,
                            "workbooks": names,
                            "part": member,
                        }
                    )

    relationships.sort(
        key=lambda item: (
            str(item.get("source_part", "")).casefold(),
            str(item.get("id", "")),
            str(item.get("target", "")).casefold(),
        )
    )
    formula_references.sort(
        key=lambda item: (
            str(item.get("sheet", "")).casefold(),
            _coordinate_sort_key(item.get("cell")),
        )
    )
    result = {
        "path": str(source_path),
        "has_external_links": bool(
            relationships or external_parts or formula_references
        ),
        "workbooks": sorted(workbook_names, key=str.casefold),
        "relationships": relationships,
        "external_link_parts": external_parts,
        "formula_references": formula_references,
        "parse_errors": parse_errors,
    }
    return result


def inventory_workbook(
    workbook: Any, source_path: str | Path | None = None
) -> dict[str, Any]:
    """Produit un inventaire simple des feuilles, tables et noms definis.

    Si ``source_path`` est fourni, l'inventaire OOXML des liens externes est
    inclus. Aucun chemin n'est deduit de ``workbook`` afin de ne pas dependre
    d'attributs internes et de garantir que le bon fichier est inspecte.
    """

    sheets: list[dict[str, Any]] = []
    all_tables: list[dict[str, Any]] = []
    for index, worksheet in enumerate(getattr(workbook, "worksheets", ())):
        tables: list[dict[str, Any]] = []
        table_collection = getattr(worksheet, "tables", None)
        try:
            table_values = (
                table_collection.values() if table_collection is not None else ()
            )
        except AttributeError:
            table_values = ()
        for table in table_values:
            record = {
                "sheet": worksheet.title,
                "name": getattr(table, "name", None),
                "display_name": getattr(table, "displayName", None),
                "ref": getattr(table, "ref", None),
            }
            tables.append(record)
            all_tables.append(record.copy())
        bounds = effective_bounds(worksheet)
        sheets.append(
            {
                "name": worksheet.title,
                "index": index,
                "state": getattr(worksheet, "sheet_state", "visible"),
                "effective_bounds": list(bounds) if bounds is not None else None,
                "tables": tables,
            }
        )

    result: dict[str, Any] = {
        "sheet_names": [sheet["name"] for sheet in sheets],
        "sheets": sheets,
        "tables": all_tables,
        "defined_names": _defined_name_inventory(workbook),
    }
    if source_path is not None:
        result["external_links"] = inspect_external_links(source_path)
    return result


def _defined_name_inventory(workbook: Any) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    seen: set[tuple[str | None, str | None, str | None]] = set()

    def add_names(collection: Any, scope: str | None) -> None:
        if collection is None:
            return
        try:
            values = collection.values()
        except AttributeError:
            return
        for defined_name in values:
            name = getattr(defined_name, "name", None)
            attr_text = getattr(defined_name, "attr_text", None)
            actual_scope = scope
            local_sheet_id = getattr(defined_name, "localSheetId", None)
            if actual_scope is None and isinstance(local_sheet_id, int):
                worksheets = getattr(workbook, "worksheets", ())
                if 0 <= local_sheet_id < len(worksheets):
                    actual_scope = worksheets[local_sheet_id].title
            key = (actual_scope, name, attr_text)
            if key in seen:
                continue
            seen.add(key)
            records.append(
                {
                    "name": name,
                    "scope": actual_scope,
                    "value": attr_text,
                    "type": getattr(defined_name, "type", None),
                    "hidden": bool(getattr(defined_name, "hidden", False)),
                }
            )

    add_names(getattr(workbook, "defined_names", None), None)
    for worksheet in getattr(workbook, "worksheets", ()):
        add_names(getattr(worksheet, "defined_names", None), worksheet.title)
    return sorted(
        records,
        key=lambda item: (
            str(item["scope"] or "").casefold(),
            str(item["name"] or "").casefold(),
            str(item["value"] or ""),
        ),
    )


def _safe_range_boundaries(reference: Any) -> tuple[int, int, int, int] | None:
    if not isinstance(reference, str) or not reference:
        return None
    try:
        min_column, min_row, max_column, max_row = range_boundaries(reference)
    except (TypeError, ValueError):
        return None
    if None in (min_column, min_row, max_column, max_row):
        return None
    return min_column, min_row, max_column, max_row


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _relationship_source_part(relationship_part: str) -> str:
    path = PurePosixPath(relationship_part)
    if path.parent.name != "_rels" or not path.name.endswith(".rels"):
        return relationship_part
    source_name = path.name[: -len(".rels")]
    source_parent = path.parent.parent
    return str(source_parent / source_name)


def _resolve_relationship_target(source_part: str, target: str | None) -> str | None:
    if not target:
        return None
    if re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", target):
        return target
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _is_external_link_relationship(
    source_part: str, relationship_type: str, target_mode: str | None
) -> bool:
    relation_kind = relationship_type.rsplit("/", 1)[-1].casefold()
    if relation_kind.startswith("externallink"):
        return True
    return (
        source_part.startswith("xl/externalLinks/")
        and (target_mode or "").casefold() == "external"
    )


def _workbook_name_from_target(target: str) -> str | None:
    # Les URI file:// peuvent utiliser les deux separateurs suivant leur origine.
    leaf = re.split(r"[/\\]", target.rstrip("/\\"))[-1]
    leaf = leaf.split("?", 1)[0].split("#", 1)[0]
    if re.search(r"\.(?:xlsx|xlsm|xlsb|xls|xlam)$", leaf, re.IGNORECASE):
        return leaf
    return None


def _worksheet_part_names(
    archive: ZipFile, parse_errors: list[dict[str, str]]
) -> list[tuple[str, str]]:
    """Associe chaque partie worksheet a son titre via les relations OOXML."""

    try:
        workbook_root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        rels_root = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    except (ElementTree.ParseError, KeyError) as exc:
        parse_errors.append({"part": "xl/workbook.xml", "error": str(exc)})
        return [
            (name, PurePosixPath(name).stem)
            for name in sorted(archive.namelist())
            if name.startswith("xl/worksheets/")
            and name.endswith(".xml")
            and "/_rels/" not in name
        ]

    targets: dict[str, str] = {}
    for relation in rels_root:
        if _local_name(relation.tag) != "Relationship":
            continue
        relation_id = relation.attrib.get("Id")
        target = relation.attrib.get("Target")
        if relation_id and target:
            targets[relation_id] = (
                _resolve_relationship_target("xl/workbook.xml", target) or target
            )

    result: list[tuple[str, str]] = []
    for element in workbook_root.iter():
        if _local_name(element.tag) != "sheet":
            continue
        sheet_name = element.attrib.get("name")
        relation_id = next(
            (
                value
                for attribute, value in element.attrib.items()
                if _local_name(attribute) == "id"
            ),
            None,
        )
        target = targets.get(relation_id or "")
        if sheet_name and target:
            result.append((target, sheet_name))
    return result


def _coordinate_sort_key(value: Any) -> tuple[int, int, str]:
    if not isinstance(value, str):
        return (2**31 - 1, 2**31 - 1, "")
    match = re.fullmatch(r"([A-Za-z]+)([1-9][0-9]*)", value)
    if match is None:
        return (2**31 - 1, 2**31 - 1, value)
    column = 0
    for character in match.group(1).upper():
        column = column * 26 + ord(character) - 64
    return int(match.group(2)), column, value


# Alias courts utiles pour les appelants qui parlent d'un inventaire de liens.
inventory_external_links = inspect_external_links
discover_workbooks = discover_xlsx_files
pair_workbooks = match_workbooks


__all__ = [
    "discover_workbooks",
    "discover_xlsx_files",
    "effective_bounds",
    "inspect_external_links",
    "inventory_external_links",
    "inventory_workbook",
    "load_workbook_for_analysis",
    "match_workbooks",
    "pair_workbooks",
]
