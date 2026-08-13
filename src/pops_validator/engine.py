"""Orchestration d'un lot de classeurs POPS."""

from __future__ import annotations

from pathlib import Path
from typing import Callable

from .analyzer import analyse_pair
from .models import CountryResult, RunResult
from .workbook_io import match_workbooks


ProgressCallback = Callable[[int, int, str], None]


def run_validation(
    sent_directory: str | Path,
    received_directory: str | Path,
    *,
    kpi_sheet: str = "KPIs",
    progress: ProgressCallback | None = None,
) -> RunResult:
    """Découvre, apparie et analyse tous les fichiers `.xlsx` du lot."""

    sent_directory = Path(sent_directory)
    received_directory = Path(received_directory)
    matching = match_workbooks(sent_directory, received_directory)
    records = [
        *matching["matched"],
        *matching["missing_received"],
        *matching["missing_sent"],
    ]
    records.sort(
        key=lambda item: (
            str(item["country"]).casefold(),
            str(item["file_name"]).casefold(),
        )
    )
    run = RunResult(
        sent_directory=str(sent_directory.resolve()),
        received_directory=str(received_directory.resolve()),
        kpi_sheet=kpi_sheet,
        discovered_sent_file_count=(
            len(matching["matched"])
            + len(matching["missing_received"])
            + sum(
                len(collision["sent_paths"]) + (1 if collision.get("sent_path") else 0)
                for collision in matching["collisions"]
            )
        ),
    )
    total = len(records) + len(matching["collisions"])
    completed = 0
    for record in records:
        country = str(record["country"])
        if progress:
            progress(completed + 1, total, country)
        if record["sent_path"] and record["received_path"]:
            result = analyse_pair(
                str(record["sent_path"]),
                str(record["received_path"]),
                kpi_sheet=kpi_sheet,
                country=country,
            )
        else:
            result = CountryResult(
                country=country,
                file_name=str(record["file_name"]),
                sent_path=_resolved_or_none(record["sent_path"]),
                received_path=_resolved_or_none(record["received_path"]),
            )
            if record["received_path"] is None:
                result.notes.append("Fichier reçu manquant : aucune analyse possible.")
            else:
                result.notes.append(
                    "Fichier reçu sans modèle envoyé correspondant : aucune comparaison possible."
                )
        run.countries.append(result)
        completed += 1

    for collision in matching["collisions"]:
        paths = [*collision["sent_paths"], *collision["received_paths"]]
        single_sent = collision.get("sent_path")
        single_received = collision.get("received_path")
        if single_sent:
            paths.append(single_sent)
        if single_received:
            paths.append(single_received)
        file_name = Path(paths[0]).name if paths else str(collision["key"])
        result = CountryResult(
            country=Path(file_name).stem,
            file_name=file_name,
            sent_path=_resolved_or_none(single_sent),
            received_path=_resolved_or_none(single_received),
            pairing_ambiguous=True,
        )
        result.notes.append(
            "Collision de noms insensibles à la casse : "
            + "; ".join(sorted(set(paths)))
        )
        run.countries.append(result)
        completed += 1

    run.finalise()
    if progress:
        progress(completed, total, "Terminé")
    return run


def _resolved_or_none(path: object) -> str | None:
    return str(Path(str(path)).resolve()) if path else None


__all__ = ["run_validation"]
