"""Analyse pragmatique des formules et de leurs dependances Excel.

Le module ne cherche pas a etre un moteur de calcul Excel.  Il reconnait les
references A1 que :mod:`openpyxl` expose dans les formules, resout les noms
definis simples et construit un index inverse (cellule source -> formules qui
la lisent).  Les grandes plages sont conservees sous une forme compacte afin
d'eviter de materialiser, par exemple, les 1 048 576 cellules de ``A:A``.
"""

from __future__ import annotations

from collections import defaultdict, deque
from dataclasses import dataclass
import re
from typing import Any, Iterable, Iterator, TYPE_CHECKING

from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import (
    get_column_letter,
    range_boundaries,
)

from .models import DependencySummary

if TYPE_CHECKING:  # pragma: no cover - imports used only by type checkers
    from openpyxl.cell.cell import Cell
    from openpyxl.workbook.workbook import Workbook
    from openpyxl.worksheet.worksheet import Worksheet


EXCEL_MAX_ROW = 1_048_576
EXCEL_MAX_COLUMN = 16_384

_REF_ERROR_RE = re.compile(r"#REF!", re.IGNORECASE)
_FALLBACK_A1_RE = re.compile(
    r"(?<![A-Za-z0-9_.])"
    r"(?:(?:'(?:[^']|'')+'|[A-Za-z_\\][A-Za-z0-9_.\\]*)!)?"
    r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*"
    r"(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?"
    r"(?![A-Za-z0-9_])"
)


def _formula_text(value: Any) -> str | None:
    """Retourne le texte d'une formule ordinaire ou matricielle openpyxl."""

    if isinstance(value, str):
        return value if len(value) > 1 and value.startswith("=") else None
    # Depuis openpyxl 3.1, les formules matricielles peuvent etre exposees par
    # un objet ArrayFormula dont ``text`` porte la formule effective.
    text = getattr(value, "text", None)
    return (
        text
        if isinstance(text, str) and len(text) > 1 and text.startswith("=")
        else None
    )


def is_formula(value: Any) -> bool:
    """Retourne ``True`` uniquement pour une formule Excel textuelle.

    ``openpyxl`` represente les formules ordinaires par une chaine commencant
    par ``=``. Les chaines avec un espace avant ``=`` ne sont pas des formules
    Excel valides et sont donc volontairement refusees.
    """

    return _formula_text(value) is not None


def normalise_formula(formula: Any) -> str | None:
    """Produit une forme stable pour comparer deux formules.

    Les espaces syntaxiquement insignifiants et la casse hors des constantes
    texte sont ignores. Les signes ``$`` restent conserves, car leur changement
    peut modifier le comportement de la formule lors d'une copie.

    Les valeurs non textuelles donnent ``None``. Une chaine qui n'est pas une
    formule est simplement nettoyee de ses espaces de bord.
    """

    original_is_text = isinstance(formula, str)
    formula_text = _formula_text(formula)
    if formula_text is None and not original_is_text:
        return None
    stripped = formula_text.strip() if formula_text is not None else formula.strip()
    if not stripped.startswith("="):
        return stripped

    try:
        tokens = Tokenizer(stripped).items
    except Exception:
        # Un classeur endommage ne doit jamais interrompre toute l'analyse.
        return "=" + _normalise_outside_text_literals(stripped[1:])

    parts: list[str] = []
    for index, token in enumerate(tokens):
        if token.type == "WHITE-SPACE":
            # Dans ``A:A 1:1``, l'espace est l'operateur d'intersection Excel
            # et ne doit pas disparaitre. Les espaces de presentation, eux,
            # restent ignores.
            previous_token = _neighbouring_token(tokens, index, -1)
            next_token = _neighbouring_token(tokens, index, 1)
            if _can_end_reference(previous_token) and _can_start_reference(next_token):
                parts.append(" ")
            continue
        if token.type == "OPERAND" and token.subtype == "TEXT":
            parts.append(token.value)
        else:
            parts.append(token.value.upper())
    return "=" + "".join(parts)


# Variante orthographique pratique pour les appelants anglophones.
normalize_formula = normalise_formula


def _neighbouring_token(tokens: list[Any], index: int, direction: int) -> Any:
    index += direction
    while 0 <= index < len(tokens):
        if tokens[index].type != "WHITE-SPACE":
            return tokens[index]
        index += direction
    return None


def _can_end_reference(token: Any) -> bool:
    return token is not None and (
        (token.type == "OPERAND" and token.subtype == "RANGE")
        or (token.type in {"PAREN", "FUNC"} and token.subtype == "CLOSE")
    )


def _can_start_reference(token: Any) -> bool:
    return token is not None and (
        (token.type == "OPERAND" and token.subtype == "RANGE")
        or (token.type in {"PAREN", "FUNC"} and token.subtype == "OPEN")
    )


def contains_ref_error(value: Any) -> bool:
    """Detecte ``#REF!`` hors des constantes texte d'une formule/cellule."""

    formula_text = _formula_text(value)
    if formula_text is None:
        formula_text = value if isinstance(value, str) else None
    if formula_text is None or not _REF_ERROR_RE.search(formula_text):
        return False
    try:
        token_input = (
            formula_text if formula_text.startswith("=") else "=" + formula_text
        )
        for token in Tokenizer(token_input).items:
            if token.type == "OPERAND" and token.subtype == "TEXT":
                continue
            if _REF_ERROR_RE.search(token.value):
                return True
        return False
    except Exception:
        return bool(_REF_ERROR_RE.search(_remove_double_quoted_literals(formula_text)))


def contains_external_reference(value: Any) -> bool:
    """Detecte une reference vers un autre classeur.

    Excel encode normalement ces references sous la forme
    ``'[Classeur.xlsx]Feuille'!A1`` ou ``[Classeur.xlsx]NomDefini``. Les
    references structurees internes (``Tableau[Colonne]``) ne sont pas
    confondues avec des liens externes.
    """

    formula_text = _formula_text(value)
    if formula_text is None:
        formula_text = value if isinstance(value, str) else None
    if formula_text is None or "[" not in formula_text or "]" not in formula_text:
        return False
    try:
        token_input = (
            formula_text if formula_text.startswith("=") else "=" + formula_text
        )
        tokens = Tokenizer(token_input).items
    except Exception:
        return _external_reference_in_text(_remove_double_quoted_literals(formula_text))

    return any(
        token.type == "OPERAND"
        and token.subtype == "RANGE"
        and _external_reference_in_token(token.value)
        for token in tokens
    )


@dataclass(frozen=True, order=True, slots=True)
class CellReference:
    """Reference absolue logique a une cellule d'un classeur."""

    sheet: str
    coordinate: str

    def __post_init__(self) -> None:
        if not isinstance(self.sheet, str) or not self.sheet:
            raise ValueError("Le nom de feuille ne peut pas etre vide")
        coordinate = _normalise_single_coordinate(self.coordinate)
        if coordinate is None:
            raise ValueError(f"Coordonnee A1 invalide: {self.coordinate!r}")
        object.__setattr__(self, "coordinate", coordinate)

    @property
    def qualified_coordinate(self) -> str:
        """Coordonnee lisible, avec apostrophes seulement si necessaire."""

        sheet = self.sheet
        if re.fullmatch(r"[A-Za-z_\\][A-Za-z0-9_.\\]*", sheet):
            rendered_sheet = sheet
        else:
            rendered_sheet = "'" + sheet.replace("'", "''") + "'"
        return f"{rendered_sheet}!{self.coordinate}"

    def __str__(self) -> str:
        return self.qualified_coordinate


@dataclass(frozen=True, slots=True)
class CellRangeReference:
    """Plage A1 rectangulaire, stockee sans expansion en cellules."""

    sheet: str
    min_column: int
    min_row: int
    max_column: int
    max_row: int

    def __post_init__(self) -> None:
        if not self.sheet:
            raise ValueError("Le nom de feuille ne peut pas etre vide")
        if not (
            1 <= self.min_column <= self.max_column <= EXCEL_MAX_COLUMN
            and 1 <= self.min_row <= self.max_row <= EXCEL_MAX_ROW
        ):
            raise ValueError("Plage hors des limites Excel")

    @property
    def cell_count(self) -> int:
        return (self.max_column - self.min_column + 1) * (
            self.max_row - self.min_row + 1
        )

    @property
    def coordinate(self) -> str:
        start = f"{get_column_letter(self.min_column)}{self.min_row}"
        end = f"{get_column_letter(self.max_column)}{self.max_row}"
        return start if start == end else f"{start}:{end}"

    def contains(self, reference: CellReference) -> bool:
        if self.sheet.casefold() != reference.sheet.casefold():
            return False
        row, column = _coordinate_numbers(reference.coordinate)
        return (
            self.min_column <= column <= self.max_column
            and self.min_row <= row <= self.max_row
        )

    def iter_cells(self, limit: int | None = None) -> Iterator[CellReference]:
        emitted = 0
        for row in range(self.min_row, self.max_row + 1):
            for column in range(self.min_column, self.max_column + 1):
                if limit is not None and emitted >= limit:
                    return
                yield CellReference(self.sheet, f"{get_column_letter(column)}{row}")
                emitted += 1


def extract_references(
    formula: Any,
    current_sheet: str,
    workbook: "Workbook | None" = None,
    *,
    max_range_cells: int = 10_000,
) -> set[CellReference]:
    """Extrait les cellules A1 lues par une formule.

    Les references relatives/absolues, les feuilles entre apostrophes, les
    plages et les noms definis simples sont pris en charge. Une plage est
    developpee en au plus ``max_range_cells`` cellules; cette limite est
    appliquee a chaque plage et evite une explosion memoire sur ``A:A``.
    Le graphe :class:`FormulaDependencyGraph` conserve, lui, les grandes plages
    de facon compacte et ne perd donc pas leurs dependances.
    """

    if max_range_cells < 1:
        raise ValueError("max_range_cells doit etre strictement positif")
    ranges = _extract_reference_ranges(formula, current_sheet, workbook)
    references: set[CellReference] = set()
    for cell_range in ranges:
        references.update(cell_range.iter_cells(limit=max_range_cells))
    return references


extract_a1_references = extract_references
extract_formula_references = extract_references


class FormulaDependencyGraph:
    """Index inverse des dependances formule -> cellules d'un classeur.

    La construction est bornee par ``max_formula_cells`` et
    ``max_range_dependencies``. Les petites plages sont indexees cellule par
    cellule pour des recherches rapides; les grandes restent compactes et sont
    testees par appartenance lors d'une requete.
    """

    def __init__(
        self,
        workbook: "Workbook",
        *,
        max_formula_cells: int = 200_000,
        max_range_dependencies: int = 1_000_000,
        max_expanded_range_cells: int = 2_000,
        max_indexed_edges: int = 500_000,
    ) -> None:
        for name, value in (
            ("max_formula_cells", max_formula_cells),
            ("max_range_dependencies", max_range_dependencies),
            ("max_expanded_range_cells", max_expanded_range_cells),
            ("max_indexed_edges", max_indexed_edges),
        ):
            if value < 1:
                raise ValueError(f"{name} doit etre strictement positif")

        self.workbook = workbook
        self.max_formula_cells = max_formula_cells
        self.max_range_dependencies = max_range_dependencies
        self.max_expanded_range_cells = max_expanded_range_cells
        self.max_indexed_edges = max_indexed_edges
        self.truncated = False
        self._formula_cells: set[CellReference] = set()
        self._direct: dict[CellReference, set[CellReference]] = defaultdict(set)
        self._compact_ranges: dict[
            str, list[tuple[CellRangeReference, CellReference]]
        ] = defaultdict(list)
        self._sheet_names = {
            name.casefold(): name for name in getattr(workbook, "sheetnames", ())
        }
        self._indexed_edges = 0
        self._range_dependency_count = 0
        self._build()

    @classmethod
    def from_workbook(
        cls, workbook: "Workbook", **kwargs: Any
    ) -> "FormulaDependencyGraph":
        return cls(workbook, **kwargs)

    @property
    def formula_count(self) -> int:
        return len(self._formula_cells)

    def direct_dependents(
        self,
        sheet: str | CellReference | tuple[str, str],
        coordinate: str | None = None,
    ) -> set[CellReference]:
        """Retourne les formules qui lisent directement une cellule."""

        source = self._coerce_reference(sheet, coordinate)
        result = set(self._direct.get(source, ()))
        compact_sheet = self._sheet_names.get(source.sheet.casefold(), source.sheet)
        for cell_range, formula_cell in self._compact_ranges.get(compact_sheet, ()):
            if cell_range.contains(source):
                result.add(formula_cell)
        return result

    get_direct_dependents = direct_dependents
    dependents_of = direct_dependents

    def impact_summary(
        self,
        sheet: str | CellReference | tuple[str, str],
        coordinate: str | None = None,
        *,
        max_nodes: int = 10_000,
        max_examples: int = 20,
        max_depth: int = 100,
    ) -> DependencySummary:
        """Resume l'impact transitif d'une cellule source."""

        reference = self._coerce_reference(sheet, coordinate)
        return self.impact_for_cells(
            [reference],
            max_nodes=max_nodes,
            max_examples=max_examples,
            max_depth=max_depth,
        )

    impact_for_cell = impact_summary
    get_impact = impact_summary
    summarise_impact = impact_summary

    def impact_for_cells(
        self,
        cells: Iterable[CellReference | tuple[str, str]],
        *,
        max_nodes: int = 10_000,
        max_examples: int = 20,
        max_depth: int = 100,
    ) -> DependencySummary:
        """Agrege l'impact direct et transitif de plusieurs cellules.

        Une formule atteinte a la fois directement et indirectement est comptee
        une seule fois, dans le groupe direct.
        """

        if max_nodes < 1:
            raise ValueError("max_nodes doit etre strictement positif")
        if max_examples < 0:
            raise ValueError("max_examples ne peut pas etre negatif")
        if max_depth < 1:
            raise ValueError("max_depth doit etre strictement positif")

        roots = {self._coerce_reference(cell, None) for cell in cells}
        if not roots:
            return DependencySummary(truncated=self.truncated)

        direct: set[CellReference] = set()
        for root in roots:
            direct.update(self.direct_dependents(root))
        direct.difference_update(roots)

        # Tous les directs restent comptes exactement; la borne limite surtout
        # l'exploration aval quand leur nombre est exceptionnellement eleve.
        ordered_direct = sorted(direct, key=_cell_sort_key)
        traversal_truncated = len(ordered_direct) > max_nodes
        traversed_direct = ordered_direct[:max_nodes]
        visited = set(traversed_direct)
        queue: deque[tuple[CellReference, int]] = deque(
            (reference, 1) for reference in traversed_direct
        )

        while queue:
            source, depth = queue.popleft()
            downstream = self.direct_dependents(source)
            downstream.difference_update(roots)
            unseen = downstream - visited
            if not unseen:
                continue
            if depth >= max_depth:
                traversal_truncated = True
                continue
            for dependent in sorted(unseen, key=_cell_sort_key):
                if len(visited) >= max_nodes:
                    traversal_truncated = True
                    queue.clear()
                    break
                visited.add(dependent)
                queue.append((dependent, depth + 1))

        # Les directs non explores restent tout de meme des impacts connus.
        all_known = visited | direct
        indirect = all_known - direct
        affected_sheets = sorted({cell.sheet for cell in all_known}, key=str.casefold)
        ordered_examples = sorted(all_known, key=_cell_sort_key)
        examples_truncated = len(ordered_examples) > max_examples
        example_cells = [
            cell.qualified_coordinate for cell in ordered_examples[:max_examples]
        ]
        return DependencySummary(
            direct_formula_count=len(direct),
            indirect_formula_count=len(indirect),
            affected_sheets=affected_sheets,
            example_cells=example_cells,
            truncated=self.truncated or traversal_truncated or examples_truncated,
        )

    def _build(self) -> None:
        formula_count = 0
        for worksheet in getattr(self.workbook, "worksheets", ()):
            for cell in _materialised_cells(worksheet):
                value = getattr(cell, "value", None)
                if not is_formula(value):
                    continue
                if formula_count >= self.max_formula_cells:
                    self.truncated = True
                    return
                formula_count += 1
                formula_cell = CellReference(worksheet.title, cell.coordinate)
                self._formula_cells.add(formula_cell)
                ranges = _extract_reference_ranges(
                    value, worksheet.title, self.workbook
                )
                for cell_range in ranges:
                    if self._range_dependency_count >= self.max_range_dependencies:
                        self.truncated = True
                        break
                    self._range_dependency_count += 1
                    self._index_range(cell_range, formula_cell)

    def _index_range(
        self, cell_range: CellRangeReference, formula_cell: CellReference
    ) -> None:
        can_expand = (
            cell_range.cell_count <= self.max_expanded_range_cells
            and self._indexed_edges + cell_range.cell_count <= self.max_indexed_edges
        )
        if can_expand:
            for source in cell_range.iter_cells():
                canonical_source = CellReference(
                    self._sheet_names.get(source.sheet.casefold(), source.sheet),
                    source.coordinate,
                )
                self._direct[canonical_source].add(formula_cell)
            self._indexed_edges += cell_range.cell_count
        else:
            canonical_sheet = self._sheet_names.get(
                cell_range.sheet.casefold(), cell_range.sheet
            )
            if canonical_sheet != cell_range.sheet:
                cell_range = CellRangeReference(
                    canonical_sheet,
                    cell_range.min_column,
                    cell_range.min_row,
                    cell_range.max_column,
                    cell_range.max_row,
                )
            self._compact_ranges[canonical_sheet].append((cell_range, formula_cell))

    def _coerce_reference(
        self,
        sheet: str | CellReference | tuple[str, str],
        coordinate: str | None,
    ) -> CellReference:
        if isinstance(sheet, CellReference):
            if coordinate is not None:
                raise TypeError("coordinate doit etre omis avec CellReference")
            raw_sheet, raw_coordinate = sheet.sheet, sheet.coordinate
        elif isinstance(sheet, tuple) and len(sheet) == 2:
            if coordinate is not None:
                raise TypeError("coordinate doit etre omis avec un tuple")
            raw_sheet, raw_coordinate = sheet
        elif isinstance(sheet, str) and coordinate is not None:
            raw_sheet, raw_coordinate = sheet, coordinate
        else:
            raise TypeError("Fournir (feuille, cellule) ou une CellReference")
        canonical_sheet = self._sheet_names.get(raw_sheet.casefold(), raw_sheet)
        return CellReference(canonical_sheet, raw_coordinate)


def _extract_reference_ranges(
    formula: Any,
    current_sheet: str,
    workbook: "Workbook | None",
) -> set[CellRangeReference]:
    formula_text = _formula_text(formula)
    if formula_text is None or not current_sheet:
        return set()

    try:
        range_tokens = [
            token.value
            for token in Tokenizer(formula_text).items
            if token.type == "OPERAND" and token.subtype == "RANGE"
        ]
    except Exception:
        cleaned = _remove_double_quoted_literals(formula_text)
        range_tokens = [match.group(0) for match in _FALLBACK_A1_RE.finditer(cleaned)]

    result: set[CellRangeReference] = set()
    for token_value in range_tokens:
        if _external_reference_in_token(token_value):
            continue
        result.update(_ranges_from_token(token_value, current_sheet, workbook))
    return result


def _ranges_from_token(
    token_value: str,
    current_sheet: str,
    workbook: "Workbook | None",
) -> set[CellRangeReference]:
    sheet_part, address_or_name = _split_sheet_reference(token_value)
    if address_or_name.endswith("#"):
        address_or_name = address_or_name[:-1]
    if address_or_name.startswith("@"):
        address_or_name = address_or_name[1:]

    sheet = _unquote_sheet_name(sheet_part) if sheet_part is not None else current_sheet
    sheet = _canonical_sheet_name(sheet, workbook)
    parsed = _parse_a1_range(sheet, address_or_name)
    if parsed is not None:
        return {parsed}

    table_ranges = _resolve_table_reference(address_or_name, workbook)
    if table_ranges:
        return table_ranges

    # Un prefixe de feuille peut aussi designer un nom local: Feuille!MonNom.
    scope_sheet = sheet if sheet_part is not None else current_sheet
    return _resolve_defined_name(address_or_name, scope_sheet, workbook)


def _resolve_table_reference(
    expression: str, workbook: "Workbook | None"
) -> set[CellRangeReference]:
    """Résout les références structurées explicites `Table[Colonne]`.

    Les formes qualifiées par un nom de table, `#Data`, `#Headers`, `#Totals`
    et les plages de colonnes sont couvertes. Les formes relatives `[@Col]`
    sans nom de table restent volontairement hors périmètre, car leur résolution
    exige le contexte exact de la cellule formule.
    """

    if workbook is None or not expression:
        return set()
    table_name = expression.split("[", 1)[0]
    if not table_name:
        return set()
    found: tuple[Any, Any] | None = None
    for worksheet in getattr(workbook, "worksheets", ()):
        for table in getattr(worksheet, "tables", {}).values():
            candidate = str(
                getattr(table, "displayName", None)
                or getattr(table, "name", None)
                or ""
            )
            if candidate.casefold() == table_name.casefold():
                found = worksheet, table
                break
        if found is not None:
            break
    if found is None:
        return set()

    worksheet, table = found
    try:
        min_column, min_row, max_column, max_row = range_boundaries(table.ref)
    except (TypeError, ValueError):
        return set()
    header_rows = int(getattr(table, "headerRowCount", 1) or 0)
    totals_rows = int(getattr(table, "totalsRowCount", 0) or 0)
    data_min_row = min(max_row, min_row + header_rows)
    data_max_row = max(data_min_row, max_row - totals_rows)

    column_names = [
        str(getattr(column, "name", ""))
        for column in getattr(table, "tableColumns", ())
    ]
    if len(column_names) != max_column - min_column + 1:
        column_names = [
            str(worksheet.cell(min_row, column).value or "")
            for column in range(min_column, max_column + 1)
        ]
    column_lookup = {
        name.casefold(): min_column + offset
        for offset, name in enumerate(column_names)
        if name
    }

    selectors = re.findall(r"\[([^\[\]]+)\]", expression[len(table_name) :])
    selector_words = {selector.strip().casefold() for selector in selectors}
    if "#headers" in selector_words:
        row_start = row_end = min_row
    elif "#totals" in selector_words:
        row_start = row_end = max_row
    elif "#all" in selector_words:
        row_start, row_end = min_row, max_row
    else:
        row_start, row_end = data_min_row, data_max_row

    selected_columns = [
        column_lookup[selector.strip().lstrip("@").casefold()]
        for selector in selectors
        if selector.strip().lstrip("@").casefold() in column_lookup
    ]
    if selected_columns:
        column_start, column_end = min(selected_columns), max(selected_columns)
    else:
        column_start, column_end = min_column, max_column
    return {
        CellRangeReference(
            worksheet.title,
            column_start,
            row_start,
            column_end,
            row_end,
        )
    }


def _parse_a1_range(sheet: str, address: str) -> CellRangeReference | None:
    try:
        min_column, min_row, max_column, max_row = range_boundaries(address)
    except (TypeError, ValueError):
        return None

    # openpyxl represente A:A et 1:1 par des bornes None.
    min_column = 1 if min_column is None else min_column
    max_column = EXCEL_MAX_COLUMN if max_column is None else max_column
    min_row = 1 if min_row is None else min_row
    max_row = EXCEL_MAX_ROW if max_row is None else max_row
    min_column, max_column = sorted((min_column, max_column))
    min_row, max_row = sorted((min_row, max_row))
    if not (
        1 <= min_column <= max_column <= EXCEL_MAX_COLUMN
        and 1 <= min_row <= max_row <= EXCEL_MAX_ROW
    ):
        return None
    return CellRangeReference(sheet, min_column, min_row, max_column, max_row)


def _resolve_defined_name(
    name: str,
    scope_sheet: str,
    workbook: "Workbook | None",
) -> set[CellRangeReference]:
    if workbook is None or not name or any(char in name for char in "[]"):
        return set()

    defined_name = None
    try:
        worksheet = workbook[scope_sheet]
    except (KeyError, TypeError):
        worksheet = None
    if worksheet is not None:
        defined_name = _case_insensitive_get(
            getattr(worksheet, "defined_names", None), name
        )
    if defined_name is None:
        defined_name = _case_insensitive_get(
            getattr(workbook, "defined_names", None), name
        )
    if defined_name is None:
        return set()

    try:
        destinations = list(defined_name.destinations)
    except (AttributeError, TypeError, ValueError):
        return set()

    result: set[CellRangeReference] = set()
    for destination_sheet, destination_address in destinations:
        if "[" in destination_sheet or "]" in destination_sheet:
            continue
        canonical_sheet = _canonical_sheet_name(destination_sheet, workbook)
        parsed = _parse_a1_range(canonical_sheet, destination_address)
        if parsed is not None:
            result.add(parsed)
    return result


def _case_insensitive_get(mapping: Any, key: str) -> Any:
    if mapping is None:
        return None
    try:
        value = mapping.get(key)
    except (AttributeError, TypeError):
        value = None
    if value is not None:
        return value
    try:
        for candidate, candidate_value in mapping.items():
            if str(candidate).casefold() == key.casefold():
                return candidate_value
    except (AttributeError, TypeError):
        pass
    return None


def _split_sheet_reference(value: str) -> tuple[str | None, str]:
    """Separe au dernier ``!`` situe hors d'un nom entre apostrophes."""

    in_quotes = False
    split_at: int | None = None
    index = 0
    while index < len(value):
        char = value[index]
        if char == "'":
            if in_quotes and index + 1 < len(value) and value[index + 1] == "'":
                index += 2
                continue
            in_quotes = not in_quotes
        elif char == "!" and not in_quotes:
            split_at = index
        index += 1
    if split_at is None:
        return None, value
    return value[:split_at], value[split_at + 1 :]


def _unquote_sheet_name(value: str) -> str:
    if len(value) >= 2 and value.startswith("'") and value.endswith("'"):
        return value[1:-1].replace("''", "'")
    return value


def _canonical_sheet_name(sheet: str, workbook: "Workbook | None") -> str:
    if workbook is None:
        return sheet
    folded = sheet.casefold()
    for candidate in getattr(workbook, "sheetnames", ()):
        if candidate.casefold() == folded:
            return candidate
    return sheet


def _external_reference_in_token(value: str) -> bool:
    sheet_part, _ = _split_sheet_reference(value)
    if sheet_part is not None:
        return "[" in sheet_part and "]" in sheet_part
    stripped = value.lstrip("'")
    # Un nom externe sans feuille commence par [Classeur] ; Tableau[Colonne]
    # est une reference structuree locale et ne commence pas par un crochet.
    return stripped.startswith("[") and "]" in stripped


def _external_reference_in_text(value: str) -> bool:
    for match in re.finditer(r"\[[^\[\]]+\]", value):
        before = value[: match.start()]
        after = value[match.end() :]
        if "!" in after or not before.rstrip("' "):
            return True
        # Chemin externe entre apostrophes: 'C:\\...\\[Livre]Feuille'!A1
        last_quote = before.rfind("'")
        if last_quote >= 0 and "!" in after:
            return True
    return False


def _normalise_single_coordinate(value: Any) -> str | None:
    if not isinstance(value, str):
        return None
    parsed = _parse_a1_range("_", value)
    if parsed is None or parsed.cell_count != 1:
        return None
    return parsed.coordinate


def _coordinate_numbers(coordinate: str) -> tuple[int, int]:
    match = re.fullmatch(r"([A-Z]+)([1-9][0-9]*)", coordinate)
    if match is None:  # CellReference garantit normalement ce format.
        raise ValueError(f"Coordonnee A1 invalide: {coordinate!r}")
    column = 0
    for character in match.group(1):
        column = column * 26 + ord(character) - 64
    return int(match.group(2)), column


def _cell_sort_key(reference: CellReference) -> tuple[str, int, int]:
    row, column = _coordinate_numbers(reference.coordinate)
    return reference.sheet.casefold(), row, column


def _materialised_cells(worksheet: "Worksheet") -> Iterable["Cell"]:
    # Pour un classeur normal, _cells evite de parcourir des millions de cases
    # uniquement formatees. Le repli maintient la compatibilite read-only.
    cells = getattr(worksheet, "_cells", None)
    if isinstance(cells, dict):
        return cells.values()
    return (
        cell
        for row in worksheet.iter_rows()
        for cell in row
        if getattr(cell, "value", None) is not None
    )


def _remove_double_quoted_literals(value: str) -> str:
    output: list[str] = []
    index = 0
    in_string = False
    while index < len(value):
        char = value[index]
        if char == '"':
            if in_string and index + 1 < len(value) and value[index + 1] == '"':
                index += 2
                continue
            in_string = not in_string
            output.append(" ")
        elif in_string:
            output.append(" ")
        else:
            output.append(char)
        index += 1
    return "".join(output)


def _normalise_outside_text_literals(value: str) -> str:
    output: list[str] = []
    index = 0
    in_string = False
    while index < len(value):
        char = value[index]
        if char == '"':
            output.append(char)
            if in_string and index + 1 < len(value) and value[index + 1] == '"':
                output.append('"')
                index += 2
                continue
            in_string = not in_string
        elif in_string:
            output.append(char)
        elif not char.isspace():
            output.append(char.upper())
        index += 1
    return "".join(output)


__all__ = [
    "CellReference",
    "CellRangeReference",
    "FormulaDependencyGraph",
    "contains_external_reference",
    "contains_ref_error",
    "extract_a1_references",
    "extract_formula_references",
    "extract_references",
    "is_formula",
    "normalise_formula",
    "normalize_formula",
]
