"""Crée un petit lot POPS synthétique pour la démonstration manuelle."""

from __future__ import annotations

import argparse
from pathlib import Path
import shutil

from openpyxl import Workbook, load_workbook


def build_template(path: Path) -> None:
    workbook = Workbook()
    kpis = workbook.active
    kpis.title = "KPIs"
    kpis.append(["Code KPI", "Libellé", "Historique", "Saisie pays", "Budget"])
    kpis.append(["REV", "Chiffre d'affaires", 1_250_000, 0, 1_400_000])
    kpis.append(["MARG", "Marge brute", 0.32, 0, 0.35])
    kpis.append(["FTE", "Effectifs", 120, 0, 125])
    kpis.freeze_panes = "C2"

    calculs = workbook.create_sheet("Calculs")
    calculs.append(["Indicateur", "Valeur"])
    calculs.append(["CA retenu", "='KPIs'!C2+'KPIs'!D2"])
    calculs.append(["Marge retenue", "='KPIs'!C3+'KPIs'!D3"])
    calculs.append(["Effectifs retenus", "='KPIs'!C4+'KPIs'!D4"])
    synthese = workbook.create_sheet("Synthèse")
    synthese["A1"] = "POPS — Synthèse"
    synthese["A3"] = "CA"
    synthese["B3"] = "='Calculs'!B2"
    synthese["A4"] = "Marge"
    synthese["B4"] = "='Calculs'!B3"
    workbook.save(path)
    workbook.close()


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("root", nargs="?", default="demo_data")
    args = parser.parse_args()
    root = Path(args.root)
    sent = root / "sent"
    received = root / "received"
    sent.mkdir(parents=True, exist_ok=True)
    received.mkdir(parents=True, exist_ok=True)

    for country in ("France", "Espagne", "Italie", "Belgique"):
        build_template(sent / f"{country}.xlsx")

    shutil.copy2(sent / "France.xlsx", received / "France.xlsx")
    workbook = load_workbook(received / "France.xlsx")
    workbook["KPIs"]["D2"] = 180_000
    workbook["KPIs"]["D3"] = 0.04
    workbook.save(received / "France.xlsx")
    workbook.close()

    shutil.copy2(sent / "Espagne.xlsx", received / "Espagne.xlsx")
    workbook = load_workbook(received / "Espagne.xlsx")
    workbook["KPIs"]["C2"] = 1_100_000
    workbook["Calculs"]["B3"] = 0.38
    workbook.save(received / "Espagne.xlsx")
    workbook.close()

    shutil.copy2(sent / "Italie.xlsx", received / "Italie.xlsx")
    workbook = load_workbook(received / "Italie.xlsx")
    workbook["KPIs"].delete_cols(5)
    workbook["Calculs"]["B2"] = "=#REF!+'KPIs'!D2"
    workbook.save(received / "Italie.xlsx")
    workbook.close()

    build_template(received / "Portugal.xlsx")
    print(root.resolve())


if __name__ == "__main__":
    main()
