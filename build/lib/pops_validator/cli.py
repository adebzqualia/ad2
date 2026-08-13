"""Interface en ligne de commande du validateur POPS."""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

from .engine import run_validation
from .reporting import write_reports


class FrenchArgumentParser(argparse.ArgumentParser):
    def format_help(self) -> str:
        return super().format_help().replace("options:\n", "options :\n")


def build_parser() -> argparse.ArgumentParser:
    parser = FrenchArgumentParser(
        prog="pops-validator",
        add_help=False,
        description=(
            "Compare les classeurs POPS envoyés et reçus, puis génère un "
            "rapport opérationnel en français."
        ),
    )
    parser.add_argument(
        "-h", "--help", action="help", help="Afficher cette aide et quitter"
    )
    parser.add_argument(
        "--sent-dir", default="data/sent", help="Répertoire des modèles envoyés"
    )
    parser.add_argument(
        "--received-dir", default="data/received", help="Répertoire des fichiers reçus"
    )
    parser.add_argument("--output-dir", default="output", help="Répertoire de sortie")
    parser.add_argument("--kpi-sheet", default="KPIs", help="Nom de la feuille KPI")
    parser.add_argument("--quiet", action="store_true", help="Masquer la progression")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    def progress(done: int, total: int, country: str) -> None:
        if not args.quiet:
            print(f"[{done}/{total}] {country}", file=sys.stderr)

    try:
        result = run_validation(
            args.sent_dir,
            args.received_dir,
            kpi_sheet=args.kpi_sheet,
            progress=progress,
        )
        outputs = write_reports(result, args.output_dir)
    except (FileNotFoundError, NotADirectoryError, PermissionError) as exc:
        print(f"Erreur de configuration : {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"Erreur inattendue : {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1

    metrics = result.metrics
    print(f"Rapport HTML : {Path(outputs['html']).resolve()}")
    print(
        "Résultats : "
        f"{metrics.ok_countries} OK, "
        f"{metrics.warning_countries} avertissement(s), "
        f"{metrics.error_countries} erreur(s), "
        f"{metrics.not_analysed_countries} non analysé(s)."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
