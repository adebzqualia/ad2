"""Exports machine et rapport HTML du validateur POPS.

Le module n'a volontairement aucune dépendance externe.  Le rapport produit est
autonome (CSS et JavaScript intégrés), imprimable et utilisable sans JavaScript.
Toutes les valeurs provenant des classeurs sont échappées avant leur insertion
dans le document HTML.
"""

from __future__ import annotations

import csv
import html
import io
import json
import math
from dataclasses import fields
from datetime import date, datetime
from decimal import Decimal
from enum import Enum
from pathlib import Path
from typing import Any, Iterable

from .models import Anomaly, CountryMetrics, CountryResult, RunResult, Severity, Status


_STATUS_LABELS = {
    Status.OK.value: "OK",
    Status.WARNING.value: "AVERTISSEMENT",
    Status.ERROR.value: "ERREUR",
    Status.NOT_ANALYSED.value: "NON ANALYSÉ",
}

_STATUS_CLASSES = {
    Status.OK.value: "ok",
    Status.WARNING.value: "warning",
    Status.ERROR.value: "error",
    Status.NOT_ANALYSED.value: "neutral",
}

_SEVERITY_LABELS = {
    Severity.WARNING.value: "AVERTISSEMENT",
    Severity.ERROR.value: "ERREUR",
}


def write_reports(run_result: RunResult, output_dir: str | Path) -> dict[str, Path]:
    """Écrit les quatre livrables d'une exécution.

    ``run_result`` est considéré comme finalisé par le moteur d'analyse.  Cette
    fonction ne le modifie pas : une réécriture du même résultat produit donc les
    mêmes octets. Les chemins retournés sont absolus si ``output_dir`` l'est et
    relatifs dans le cas contraire.
    """

    destination = Path(output_dir)
    destination.mkdir(parents=True, exist_ok=True)

    paths = {
        "html": destination / "report.html",
        "json": destination / "results.json",
        "countries_csv": destination / "countries.csv",
        "anomalies_csv": destination / "anomalies.csv",
    }

    data = _normalise(run_result.to_dict())
    _write_text(
        paths["json"],
        json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
    )
    _write_text(paths["countries_csv"], _countries_csv(run_result.countries))
    _write_text(paths["anomalies_csv"], _anomalies_csv(run_result.countries))
    _write_text(paths["html"], _render_html(run_result))
    return paths


def _write_text(path: Path, content: str) -> None:
    path.write_text(content, encoding="utf-8", newline="")


def _normalise(value: Any) -> Any:
    """Convertit récursivement une valeur en représentation JSON déterministe."""

    if isinstance(value, Enum):
        return value.value
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    if isinstance(value, dict):
        return {str(key): _normalise(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_normalise(item) for item in value]
    if isinstance(value, (set, frozenset)):
        items = [_normalise(item) for item in value]
        return sorted(items, key=lambda item: _json_compact(item))
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _json_compact(value: Any) -> str:
    return json.dumps(
        _normalise(value), ensure_ascii=False, sort_keys=True, separators=(",", ":")
    )


def _enum_value(value: Enum | str) -> str:
    return str(value.value if isinstance(value, Enum) else value)


def _ordered_countries(countries: Iterable[CountryResult]) -> list[CountryResult]:
    return sorted(
        countries,
        key=lambda country: (country.country.casefold(), country.file_name.casefold()),
    )


def _ordered_anomalies(country: CountryResult) -> list[Anomaly]:
    return sorted(country.anomalies, key=Anomaly.sort_key)


def _countries_csv(countries: Iterable[CountryResult]) -> str:
    metric_names = [item.name for item in fields(CountryMetrics)]
    fieldnames = [
        "country",
        "file_name",
        "status",
        "sent_path",
        "received_path",
        "analysis_error",
        "pairing_ambiguous",
        "notes",
        *metric_names,
    ]
    output = io.StringIO(newline="")
    writer = csv.DictWriter(output, fieldnames=fieldnames, lineterminator="\n")
    writer.writeheader()
    for country in _ordered_countries(countries):
        row: dict[str, Any] = {
            "country": country.country,
            "file_name": country.file_name,
            "status": _enum_value(country.status),
            "sent_path": country.sent_path or "",
            "received_path": country.received_path or "",
            "analysis_error": country.analysis_error or "",
            "pairing_ambiguous": country.pairing_ambiguous,
            "notes": _json_compact(country.notes),
        }
        row.update(
            {name: _normalise(getattr(country.metrics, name)) for name in metric_names}
        )
        writer.writerow(row)
    return output.getvalue()


def _anomalies_csv(countries: Iterable[CountryResult]) -> str:
    fieldnames = [
        "country",
        "file_name",
        "country_status",
        "anomaly_index",
        "code",
        "severity",
        "title",
        "sheet",
        "location",
        "label",
        "expected",
        "received",
        "confirmed_impacts",
        "direct_formula_count",
        "indirect_formula_count",
        "affected_sheets",
        "example_cells",
        "dependencies_truncated",
        "recommendation",
        "uncertainty",
        "details",
    ]
    output = io.StringIO(newline="")
    writer = csv.DictWriter(output, fieldnames=fieldnames, lineterminator="\n")
    writer.writeheader()
    for country in _ordered_countries(countries):
        for index, anomaly in enumerate(_ordered_anomalies(country), start=1):
            dependencies = anomaly.dependencies
            writer.writerow(
                {
                    "country": country.country,
                    "file_name": country.file_name,
                    "country_status": _enum_value(country.status),
                    "anomaly_index": index,
                    "code": anomaly.code,
                    "severity": _enum_value(anomaly.severity),
                    "title": anomaly.title,
                    "sheet": anomaly.sheet or "",
                    "location": anomaly.location or "",
                    "label": anomaly.label or "",
                    "expected": _json_compact(anomaly.expected),
                    "received": _json_compact(anomaly.received),
                    "confirmed_impacts": _json_compact(anomaly.confirmed_impacts),
                    "direct_formula_count": dependencies.direct_formula_count,
                    "indirect_formula_count": dependencies.indirect_formula_count,
                    "affected_sheets": _json_compact(dependencies.affected_sheets),
                    "example_cells": _json_compact(dependencies.example_cells),
                    "dependencies_truncated": dependencies.truncated,
                    "recommendation": anomaly.recommendation,
                    "uncertainty": anomaly.uncertainty or "",
                    "details": _json_compact(anomaly.details),
                }
            )
    return output.getvalue()


def _e(value: Any) -> str:
    return html.escape(str(value), quote=True)


def _number(value: int | float) -> str:
    if isinstance(value, float) and not value.is_integer():
        rendered = f"{value:,.1f}"
    else:
        rendered = f"{int(value):,}"
    return rendered.replace(",", "\u202f")


def _status_parts(status: Status | str) -> tuple[str, str, str]:
    value = _enum_value(status)
    return (
        value,
        _STATUS_LABELS.get(value, value.replace("_", " ")),
        _STATUS_CLASSES.get(value, "neutral"),
    )


def _badge(status: Status | str) -> str:
    value, label, css_class = _status_parts(status)
    return (
        f'<span class="badge badge--{css_class}" data-status-label="{_e(value)}">'
        f'<span aria-hidden="true" class="badge__dot"></span>{_e(label)}</span>'
    )


def _severity_badge(severity: Severity | str) -> str:
    value = _enum_value(severity)
    css_class = "error" if value == Severity.ERROR.value else "warning"
    label = _SEVERITY_LABELS.get(value, value)
    return (
        f'<span class="badge badge--{css_class}"><span aria-hidden="true" '
        f'class="badge__dot"></span>{_e(label)}</span>'
    )


def _value_text(value: Any) -> str:
    if value is None:
        return "Non renseigné"
    if value is True:
        return "Vrai"
    if value is False:
        return "Faux"
    if isinstance(value, (dict, list, tuple, set, frozenset)):
        return json.dumps(
            _normalise(value), ensure_ascii=False, indent=2, sort_keys=True
        )
    return str(_normalise(value))


def _value_block(value: Any) -> str:
    css_class = " value--empty" if value is None else ""
    return f'<pre class="value{css_class}">{_e(_value_text(value))}</pre>'


def _list_or_empty(items: Iterable[Any], empty_text: str) -> str:
    values = list(items)
    if not values:
        return f'<p class="muted">{_e(empty_text)}</p>'
    return "<ul>" + "".join(f"<li>{_e(item)}</li>" for item in values) + "</ul>"


def _chips(items: Iterable[Any], empty_text: str = "Aucun") -> str:
    values = list(items)
    if not values:
        return f'<span class="muted">{_e(empty_text)}</span>'
    return (
        '<span class="chips">'
        + "".join(f'<span class="chip">{_e(item)}</span>' for item in values)
        + "</span>"
    )


def _kpi_card(label: str, value: Any, note: str = "", tone: str = "") -> str:
    tone_class = f" kpi--{tone}" if tone else ""
    note_html = f'<span class="kpi__note">{_e(note)}</span>' if note else ""
    return (
        f'<article class="kpi{tone_class}"><span class="kpi__label">{_e(label)}</span>'
        f'<strong class="kpi__value">{_e(value)}</strong>{note_html}</article>'
    )


def _metric(label: str, value: Any, hint: str = "") -> str:
    hint_html = f'<span class="metric__hint">{_e(hint)}</span>' if hint else ""
    return (
        f'<div class="metric"><dt>{_e(label)}{hint_html}</dt>'
        f"<dd>{_e(value)}</dd></div>"
    )


def _table_from_pairs(
    caption: str, first_header: str, pairs: Iterable[tuple[Any, Any]], empty: str
) -> str:
    values = list(pairs)
    if not values:
        return f'<p class="muted">{_e(empty)}</p>'
    rows = "".join(
        f'<tr><th scope="row">{_e(key)}</th><td>{_e(_number(value))}</td></tr>'
        for key, value in values
    )
    return (
        '<div class="table-wrap"><table class="compact-table">'
        f'<caption>{_e(caption)}</caption><thead><tr><th scope="col">'
        f'{_e(first_header)}</th><th scope="col">Nombre</th></tr></thead>'
        f"<tbody>{rows}</tbody></table></div>"
    )


def _render_html(run_result: RunResult) -> str:
    countries = _ordered_countries(run_result.countries)
    global_metrics = run_result.metrics

    status_counts = {
        Status.OK.value: global_metrics.ok_countries,
        Status.WARNING.value: global_metrics.warning_countries,
        Status.ERROR.value: global_metrics.error_countries,
        Status.NOT_ANALYSED.value: global_metrics.not_analysed_countries,
    }
    status_total = sum(status_counts.values())

    country_rows: list[str] = []
    country_details: list[str] = []
    for index, country in enumerate(countries, start=1):
        status_value, _, _ = _status_parts(country.status)
        anomaly_titles = " ".join(item.title for item in country.anomalies)
        search_text = " ".join(
            (
                country.country,
                country.file_name,
                " ".join(country.notes),
                anomaly_titles,
            )
        ).casefold()
        metrics = country.metrics
        structural_changes = sum(
            (
                metrics.kpi_rows_added,
                metrics.kpi_rows_deleted,
                metrics.kpi_columns_added,
                metrics.kpi_columns_deleted,
            )
        )
        altered_formulas = (
            metrics.formulas_replaced_by_values
            + metrics.formulas_added
            + metrics.formulas_deleted
            + metrics.formulas_modified
        )
        country_rows.append(
            f'<tr data-country-row data-status="{_e(status_value)}" '
            f'data-search="{_e(search_text)}">'
            f'<th scope="row"><a href="#country-{index}">{_e(country.country)}</a></th>'
            f'<td class="filename">{_e(country.file_name)}</td>'
            f"<td>{_badge(country.status)}</td>"
            f'<td class="num">{_e(_number(metrics.root_anomalies))}</td>'
            f'<td class="num">{_e(_number(metrics.completed_kpi_inputs))} / '
            f"{_e(_number(metrics.expected_kpi_inputs))}</td>"
            f'<td class="num">{_e(_number(structural_changes))}</td>'
            f'<td class="num">{_e(_number(altered_formulas))}</td>'
            f'<td class="num">{_e(_number(metrics.ref_errors))}</td>'
            f'<td class="num">{_e(_number(metrics.potentially_affected_sheets))}</td>'
            f'<td><a class="table-action" href="#country-{index}" '
            f'aria-label="Voir le détail pour {_e(country.country)}">Voir</a></td></tr>'
        )
        country_details.append(
            _render_country(index, country, search_text, status_value)
        )

    distribution = _render_distribution(status_counts, status_total)
    overview_rows = "".join(country_rows)
    details_html = "".join(country_details)

    generated_display = _e(run_result.generated_at)
    global_cards = "".join(
        (
            _kpi_card(
                "Fichiers pays attendus",
                _number(global_metrics.expected_country_files),
                "selon le dossier d'envoi",
            ),
            _kpi_card(
                "Fichiers appariés",
                _number(global_metrics.matched_files),
                "envoyé ↔ reçu",
            ),
            _kpi_card(
                "Fichiers conformes",
                _number(global_metrics.ok_countries),
                f"{_number(global_metrics.compliant_percentage)} % des fichiers attendus",
                "ok",
            ),
            _kpi_card(
                "Avertissements",
                _number(global_metrics.warning_countries),
                "à contrôler",
                "warning",
            ),
            _kpi_card(
                "Erreurs",
                _number(global_metrics.error_countries),
                "action requise",
                "error",
            ),
            _kpi_card(
                "Retours manquants",
                _number(global_metrics.missing_received_files),
                "fichiers reçus absents",
                "neutral",
            ),
        )
    )

    operational_metrics = "".join(
        (
            _metric(
                "Pays avec changement de structure KPI",
                _number(global_metrics.countries_with_kpi_structure_changes),
            ),
            _metric(
                "Lignes KPI ajoutées / supprimées",
                f"{_number(global_metrics.total_kpi_rows_added)} / "
                f"{_number(global_metrics.total_kpi_rows_deleted)}",
            ),
            _metric(
                "Colonnes KPI ajoutées / supprimées",
                f"{_number(global_metrics.total_kpi_columns_added)} / "
                f"{_number(global_metrics.total_kpi_columns_deleted)}",
            ),
            _metric(
                "Valeurs préremplies modifiées / supprimées",
                f"{_number(global_metrics.total_modified_prefilled_kpi_values)} / "
                f"{_number(global_metrics.total_deleted_prefilled_kpi_values)}",
            ),
            _metric(
                "Formules remplacées par des valeurs",
                _number(global_metrics.total_formulas_replaced_by_values),
            ),
            _metric(
                "Formules ajoutées",
                _number(global_metrics.total_formulas_added),
            ),
            _metric(
                "Formules modifiées ou supprimées",
                _number(global_metrics.total_formulas_modified_or_deleted),
            ),
            _metric("Erreurs #REF!", _number(global_metrics.total_ref_errors)),
            _metric(
                "Fichiers reçus sans référence envoyée",
                _number(global_metrics.missing_sent_files),
            ),
        )
    )

    anomalies_by_type = _table_from_pairs(
        "Anomalies racines par type",
        "Type",
        global_metrics.root_anomalies_by_type.items(),
        "Aucune anomalie racine recensée.",
    )
    anomalies_by_severity = _table_from_pairs(
        "Anomalies racines par sévérité",
        "Sévérité",
        (
            (_SEVERITY_LABELS.get(str(key), str(key)), value)
            for key, value in global_metrics.root_anomalies_by_severity.items()
        ),
        "Aucune anomalie racine recensée.",
    )
    affected_sheets = _table_from_pairs(
        "Feuilles portant le plus d'anomalies racines",
        "Feuille",
        global_metrics.most_affected_sheets,
        "Aucune feuille affectée recensée.",
    )

    empty_hidden = " hidden" if countries else ""
    empty_table_row = (
        f'<tr id="country-table-empty"{empty_hidden}><td colspan="10" class="empty-state">'
        "Aucun pays ne correspond aux filtres.</td></tr>"
    )

    return f"""<!doctype html>
<html lang="fr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:">
  <title>Rapport de validation POPS</title>
  <style>{_CSS}</style>
</head>
<body>
  <a class="skip-link" href="#main">Aller au contenu principal</a>
  <header class="hero">
    <div class="shell hero__inner">
      <div>
        <p class="eyebrow">Contrôle opérationnel des classeurs</p>
        <h1>Rapport de validation POPS</h1>
        <p class="hero__summary">Synthèse des écarts entre les classeurs envoyés et reçus, avec regroupement des impacts sous leurs anomalies racines.</p>
      </div>
      <dl class="run-meta">
        <div><dt>Généré le</dt><dd><time datetime="{_e(run_result.generated_at)}">{generated_display}</time></dd></div>
        <div><dt>Version de l'outil</dt><dd>{_e(run_result.tool_version)}</dd></div>
        <div><dt>Feuille KPI</dt><dd>{_e(run_result.kpi_sheet)}</dd></div>
      </dl>
    </div>
  </header>

  <main id="main" class="shell">
    <nav class="section-nav" aria-label="Sommaire du rapport">
      <a href="#synthese">Synthèse</a>
      <a href="#indicateurs">Indicateurs</a>
      <a href="#pays">Pays</a>
      <a href="#details">Détails</a>
    </nav>

    <section id="synthese" class="report-section" aria-labelledby="synthese-title">
      <div class="section-heading">
        <div><p class="section-kicker">Vue globale</p><h2 id="synthese-title">Synthèse de l'exécution</h2></div>
        <p>Le statut consolide les anomalies racines et la possibilité d'analyser le fichier.</p>
      </div>
      <div class="kpi-grid">{global_cards}</div>
      {distribution}
    </section>

    <section id="indicateurs" class="report-section" aria-labelledby="indicateurs-title">
      <div class="section-heading">
        <div><p class="section-kicker">Diagnostic</p><h2 id="indicateurs-title">Indicateurs opérationnels</h2></div>
        <p>Les différences secondaires déjà expliquées restent des métriques et ne gonflent pas le nombre d'anomalies.</p>
      </div>
      <dl class="metric-grid">{operational_metrics}</dl>
      <div class="summary-tables">
        <section aria-labelledby="types-title"><h3 id="types-title">Par type</h3>{anomalies_by_type}</section>
        <section aria-labelledby="severity-title"><h3 id="severity-title">Par sévérité</h3>{anomalies_by_severity}</section>
        <section aria-labelledby="sheets-title"><h3 id="sheets-title">Feuilles avec anomalies racines</h3>{affected_sheets}</section>
      </div>
    </section>

    <section id="pays" class="report-section" aria-labelledby="pays-title">
      <div class="section-heading">
        <div><p class="section-kicker">Portefeuille</p><h2 id="pays-title">Résultats par pays</h2></div>
        <p id="filter-count" role="status" aria-live="polite">{_e(_number(len(countries)))} pays affiché(s)</p>
      </div>
      <div class="filters" role="search" aria-label="Filtrer les pays">
        <div class="field field--wide">
          <label for="country-search">Rechercher</label>
          <input id="country-search" type="search" placeholder="Pays, fichier ou anomalie…" autocomplete="off">
        </div>
        <div class="field">
          <label for="status-filter">Statut</label>
          <select id="status-filter">
            <option value="ALL">Tous les statuts</option>
            <option value="OK">OK</option>
            <option value="WARNING">Avertissement</option>
            <option value="ERROR">Erreur</option>
            <option value="NOT_ANALYSED">Non analysé</option>
          </select>
        </div>
        <button id="clear-filters" class="button" type="button">Réinitialiser</button>
      </div>
      <noscript><p class="muted">La recherche et les filtres nécessitent JavaScript ; tous les pays restent affichés ci-dessous.</p></noscript>
      <div class="table-wrap country-table-wrap">
        <table class="country-table">
          <caption>Vue consolidée des contrôles par pays</caption>
          <thead><tr>
            <th scope="col">Pays</th><th scope="col">Fichier</th><th scope="col">Statut</th>
            <th scope="col">Anomalies racines</th><th scope="col">Entrées KPI</th>
            <th scope="col">Structure KPI</th><th scope="col">Formules altérées</th>
            <th scope="col">#REF!</th><th scope="col">Feuilles potentiellement affectées</th><th scope="col"><span class="sr-only">Action</span></th>
          </tr></thead>
          <tbody>{overview_rows}{empty_table_row}</tbody>
        </table>
      </div>
    </section>

    <section id="details" class="report-section" aria-labelledby="details-title">
      <div class="section-heading">
        <div><p class="section-kicker">Analyse</p><h2 id="details-title">Détails par pays</h2></div>
        <p>Les dépendances sont estimées à partir des formules du classeur envoyé.</p>
      </div>
      <p id="detail-empty" class="empty-state" hidden>Aucun détail ne correspond aux filtres actifs.</p>
      <div class="country-details">{details_html}</div>
    </section>

    <section class="report-section provenance" aria-labelledby="source-title">
      <h2 id="source-title">Périmètre analysé</h2>
      <dl>
        <div><dt>Dossier envoyé</dt><dd>{_e(run_result.sent_directory)}</dd></div>
        <div><dt>Dossier reçu</dt><dd>{_e(run_result.received_directory)}</dd></div>
      </dl>
    </section>
  </main>

  <footer><div class="shell">Rapport POPS · Généré localement · Aucune ressource externe</div></footer>
  <script>{_JAVASCRIPT}</script>
</body>
</html>
"""


def _render_distribution(counts: dict[str, int], total: int) -> str:
    order = (
        (Status.OK.value, "OK"),
        (Status.WARNING.value, "Avertissement"),
        (Status.ERROR.value, "Erreur"),
        (Status.NOT_ANALYSED.value, "Non analysé"),
    )
    aria = ", ".join(f"{label} : {counts[value]}" for value, label in order)
    segments: list[str] = []
    legend: list[str] = []
    for value, label in order:
        css_class = _STATUS_CLASSES[value]
        count = counts[value]
        width = (100 * count / total) if total else 0
        if count:
            segments.append(
                f'<span class="distribution__segment distribution__segment--{css_class}" '
                f'style="width:{width:.4f}%" title="{_e(label)} : {_e(count)}"></span>'
            )
        legend.append(
            f'<li><span class="legend-dot legend-dot--{css_class}" aria-hidden="true"></span>'
            f"<span>{_e(label)}</span><strong>{_e(_number(count))}</strong></li>"
        )
    bar = "".join(segments) or '<span class="distribution__empty"></span>'
    return (
        '<section class="distribution" aria-labelledby="distribution-title">'
        '<div class="distribution__heading"><h3 id="distribution-title">Répartition des statuts</h3>'
        f"<span>{_e(_number(total))} pays consolidé(s)</span></div>"
        f'<div class="distribution__bar" role="img" aria-label="{_e(aria)}">{bar}</div>'
        f'<ul class="distribution__legend">{"".join(legend)}</ul></section>'
    )


def _render_country(
    index: int, country: CountryResult, search_text: str, status_value: str
) -> str:
    metrics = country.metrics
    status_badge = _badge(country.status)
    notes = _list_or_empty(country.notes, "Aucune note d'analyse.")
    analysis_error = ""
    if country.analysis_error:
        analysis_error = (
            '<div class="callout callout--error" role="alert"><strong>Analyse incomplète</strong>'
            f"<p>{_e(country.analysis_error)}</p></div>"
        )
    elif country.pairing_ambiguous:
        analysis_error = (
            '<div class="callout callout--uncertain" role="alert"><strong>Appariement ambigu</strong>'
            "<p>Plusieurs fichiers portent le même nom logique ; aucune comparaison fiable n'a été effectuée.</p></div>"
        )

    paths: list[str] = []
    if country.sent_path:
        paths.append(
            f"<div><dt>Référence envoyée</dt><dd>{_e(country.sent_path)}</dd></div>"
        )
    else:
        missing_label = (
            "Plusieurs candidats — voir les notes"
            if country.pairing_ambiguous
            else "Fichier absent"
        )
        paths.append(
            f'<div><dt>Référence envoyée</dt><dd class="muted">{_e(missing_label)}</dd></div>'
        )
    if country.received_path:
        paths.append(
            f"<div><dt>Fichier reçu</dt><dd>{_e(country.received_path)}</dd></div>"
        )
    else:
        missing_label = (
            "Plusieurs candidats — voir les notes"
            if country.pairing_ambiguous
            else "Fichier absent"
        )
        paths.append(
            f'<div><dt>Fichier reçu</dt><dd class="muted">{_e(missing_label)}</dd></div>'
        )

    metric_items = "".join(
        (
            _metric(
                "Feuilles envoyées / reçues",
                f"{_number(metrics.sent_sheet_count)} / {_number(metrics.received_sheet_count)}",
            ),
            _metric(
                "Dimensions KPI envoyées",
                f"{_number(metrics.kpi_sent_rows)} × {_number(metrics.kpi_sent_columns)}",
                "lignes × colonnes",
            ),
            _metric(
                "Dimensions KPI reçues",
                f"{_number(metrics.kpi_received_rows)} × {_number(metrics.kpi_received_columns)}",
                "lignes × colonnes",
            ),
            _metric(
                "Entrées KPI complétées / attendues",
                f"{_number(metrics.completed_kpi_inputs)} / {_number(metrics.expected_kpi_inputs)}",
            ),
            _metric(
                "Valeurs préremplies modifiées / supprimées",
                f"{_number(metrics.modified_prefilled_kpi_values)} / "
                f"{_number(metrics.deleted_prefilled_kpi_values)}",
            ),
            _metric(
                "Lignes KPI ajoutées / supprimées",
                f"{_number(metrics.kpi_rows_added)} / {_number(metrics.kpi_rows_deleted)}",
            ),
            _metric(
                "Colonnes KPI ajoutées / supprimées",
                f"{_number(metrics.kpi_columns_added)} / {_number(metrics.kpi_columns_deleted)}",
            ),
            _metric(
                "Formules remplacées par des valeurs",
                _number(metrics.formulas_replaced_by_values),
            ),
            _metric("Formules ajoutées", _number(metrics.formulas_added)),
            _metric(
                "Formules modifiées / supprimées",
                f"{_number(metrics.formulas_modified)} / {_number(metrics.formulas_deleted)}",
            ),
            _metric("Erreurs #REF!", _number(metrics.ref_errors)),
            _metric(
                "Liens externes inattendus",
                _number(metrics.unexpected_external_links),
            ),
            _metric(
                "Feuilles potentiellement affectées",
                _number(metrics.potentially_affected_sheets),
            ),
            _metric("Anomalies racines", _number(metrics.root_anomalies)),
        )
    )

    anomalies = _ordered_anomalies(country)
    if anomalies:
        anomalies_html = "".join(
            _render_anomaly(item, anomaly_index)
            for anomaly_index, item in enumerate(anomalies, start=1)
        )
    elif country.status is Status.OK:
        anomalies_html = (
            '<div class="callout callout--ok"><strong>Aucune anomalie racine détectée</strong>'
            "<p>Les observations éventuelles restent limitées aux métriques ci-dessus.</p></div>"
        )
    else:
        anomalies_html = (
            '<div class="callout callout--uncertain"><strong>Analyse non réalisée ou incomplète</strong>'
            "<p>Aucune conclusion de conformité ne peut être tirée pour ce fichier.</p></div>"
        )

    return f"""
<article id="country-{index}" class="country-card" data-country-detail data-status="{_e(status_value)}" data-search="{_e(search_text)}">
  <header class="country-card__header">
    <div><p class="country-card__file">{_e(country.file_name)}</p><h3>{_e(country.country)}</h3></div>
    {status_badge}
  </header>
  {analysis_error}
  <details class="source-files"><summary>Fichiers comparés</summary><dl>{''.join(paths)}</dl></details>
  <section aria-labelledby="country-{index}-metrics"><h4 id="country-{index}-metrics">Indicateurs du pays</h4><dl class="metric-grid metric-grid--country">{metric_items}</dl></section>
  <section aria-labelledby="country-{index}-notes"><h4 id="country-{index}-notes">Notes d'analyse</h4>{notes}</section>
  <section class="anomaly-list" aria-labelledby="country-{index}-anomalies"><h4 id="country-{index}-anomalies">Anomalies racines</h4>{anomalies_html}</section>
  <a class="back-link" href="#pays">Retour à la liste des pays ↑</a>
</article>"""


def _render_anomaly(anomaly: Anomaly, index: int) -> str:
    dependencies = anomaly.dependencies
    context_items: list[str] = []
    if anomaly.sheet:
        context_items.append(f"<dt>Feuille</dt><dd>{_e(anomaly.sheet)}</dd>")
    if anomaly.location:
        context_items.append(f"<dt>Emplacement</dt><dd>{_e(anomaly.location)}</dd>")
    if anomaly.label:
        context_items.append(f"<dt>Libellé</dt><dd>{_e(anomaly.label)}</dd>")
    context = (
        f'<dl class="anomaly-context">{"".join(context_items)}</dl>'
        if context_items
        else ""
    )

    recommendation = anomaly.recommendation or (
        "Vérifier l'écart avec le pays et restaurer la valeur ou la logique du modèle "
        "de référence si la modification n'est pas justifiée."
    )
    uncertainty_class = " callout--uncertain" if anomaly.uncertainty else ""
    uncertainty_text = (
        anomaly.uncertainty
        or "Aucune incertitude particulière n'est signalée pour ce diagnostic."
    )
    uncertainty = (
        f'<div class="callout{uncertainty_class}"><strong>Incertitude du diagnostic</strong>'
        f"<p>{_e(uncertainty_text)}</p></div>"
    )

    truncated = ""
    if dependencies.truncated:
        truncated = '<p class="dependency-note">La liste des dépendances est tronquée ; les totaux restent indicatifs.</p>'

    details = ""
    if anomaly.details:
        details_json = json.dumps(
            _normalise(anomaly.details), ensure_ascii=False, indent=2, sort_keys=True
        )
        details = (
            '<details class="technical-details"><summary>Détails techniques</summary>'
            f"<pre>{_e(details_json)}</pre></details>"
        )

    return f"""
<article class="anomaly anomaly--{_STATUS_CLASSES.get(_enum_value(anomaly.severity), 'warning')}">
  <header class="anomaly__header">
    <div class="anomaly__heading"><span class="anomaly__index">Anomalie {index}</span>{_severity_badge(anomaly.severity)}<span class="anomaly__code">{_e(anomaly.code)}</span></div>
    <h5>{_e(anomaly.title)}</h5>
  </header>
  {context}
  <div class="comparison" aria-label="Comparaison de l'état attendu et reçu">
    <section><h6>Attendu</h6>{_value_block(anomaly.expected)}</section>
    <section><h6>Reçu</h6>{_value_block(anomaly.received)}</section>
  </div>
  <div class="anomaly-columns">
    <section><h6>Impacts confirmés</h6>{_list_or_empty(anomaly.confirmed_impacts, 'Aucun impact confirmé.')}</section>
    <section class="dependencies"><h6>Dépendances potentielles du modèle</h6>
      <dl>
        <div><dt>Formules directes</dt><dd>{_e(_number(dependencies.direct_formula_count))}</dd></div>
        <div><dt>Formules indirectes</dt><dd>{_e(_number(dependencies.indirect_formula_count))}</dd></div>
        <div><dt>Feuilles affectées</dt><dd>{_chips(dependencies.affected_sheets)}</dd></div>
        <div><dt>Cellules exemples</dt><dd>{_chips(dependencies.example_cells)}</dd></div>
      </dl>{truncated}
    </section>
  </div>
  <div class="recommendation"><h6>Action recommandée</h6><p>{_e(recommendation)}</p></div>
  {uncertainty}{details}
</article>"""


_JAVASCRIPT = r"""
(() => {
  'use strict';
  const search = document.getElementById('country-search');
  const status = document.getElementById('status-filter');
  const clear = document.getElementById('clear-filters');
  const rows = Array.from(document.querySelectorAll('[data-country-row]'));
  const details = Array.from(document.querySelectorAll('[data-country-detail]'));
  const tableEmpty = document.getElementById('country-table-empty');
  const detailEmpty = document.getElementById('detail-empty');
  const count = document.getElementById('filter-count');

  const normalise = (text) => text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLocaleLowerCase('fr');

  function matches(element, query, selectedStatus) {
    const sameStatus = selectedStatus === 'ALL' || element.dataset.status === selectedStatus;
    return sameStatus && normalise(element.dataset.search || '').includes(query);
  }

  function applyFilters() {
    const query = normalise(search.value.trim());
    const selectedStatus = status.value;
    let visible = 0;
    rows.forEach((row) => {
      const show = matches(row, query, selectedStatus);
      row.hidden = !show;
      if (show) visible += 1;
    });
    details.forEach((card) => {
      card.hidden = !matches(card, query, selectedStatus);
    });
    tableEmpty.hidden = visible !== 0;
    detailEmpty.hidden = visible !== 0;
    count.textContent = `${visible} pays affiché(s)`;
  }

  search.addEventListener('input', applyFilters);
  status.addEventListener('change', applyFilters);
  clear.addEventListener('click', () => {
    search.value = '';
    status.value = 'ALL';
    applyFilters();
    search.focus();
  });
  applyFilters();
})();
"""


_CSS = r"""
:root {
  --ink: #182230;
  --muted: #5d6b7d;
  --line: #dce3eb;
  --surface: #ffffff;
  --surface-alt: #f5f7fa;
  --navy: #123250;
  --blue: #1769aa;
  --ok: #16734a;
  --ok-bg: #eaf7f0;
  --warning: #855b00;
  --warning-bg: #fff4cf;
  --error: #b42318;
  --error-bg: #ffebe9;
  --neutral: #596579;
  --neutral-bg: #edf0f4;
  --shadow: 0 9px 28px rgba(22, 45, 70, .08);
  color-scheme: light;
  font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  font-size: 16px;
}
* { box-sizing: border-box; }
html { max-width: 100%; overflow-x: hidden; scroll-behavior: smooth; }
body { max-width: 100%; margin: 0; overflow-x: hidden; color: var(--ink); background: var(--surface-alt); line-height: 1.5; }
a { color: #075f9e; text-underline-offset: .15em; }
a:hover { color: #003e69; }
a:focus-visible, button:focus-visible, input:focus-visible, select:focus-visible, summary:focus-visible {
  outline: 3px solid #58a8df; outline-offset: 2px;
}
.shell { width: min(1180px, calc(100% - 2rem)); margin-inline: auto; }
.skip-link { position: fixed; z-index: 100; left: 1rem; top: -5rem; padding: .7rem 1rem; background: white; color: black; border-radius: .4rem; }
.skip-link:focus { top: 1rem; }
.hero { color: white; background: linear-gradient(125deg, #0c2b47 0%, #174e72 65%, #176b78 100%); border-bottom: 4px solid #62c7b3; }
.hero__inner { display: grid; grid-template-columns: minmax(0, 1.7fr) minmax(16rem, .7fr); gap: 3rem; align-items: end; padding-block: 3.5rem 3rem; }
.eyebrow, .section-kicker { margin: 0 0 .4rem; color: #63d5c1; font-size: .76rem; font-weight: 800; letter-spacing: .11em; text-transform: uppercase; }
h1 { margin: 0; font-size: clamp(2rem, 5vw, 3.3rem); line-height: 1.08; letter-spacing: -.035em; }
.hero__summary { max-width: 48rem; margin: 1rem 0 0; color: #dcecf5; font-size: 1.08rem; }
.run-meta { margin: 0; padding: 1rem 1.1rem; border: 1px solid rgba(255,255,255,.23); border-radius: .75rem; background: rgba(255,255,255,.08); }
.run-meta div + div { margin-top: .7rem; padding-top: .7rem; border-top: 1px solid rgba(255,255,255,.15); }
.run-meta dt { color: #bad5e4; font-size: .74rem; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; }
.run-meta dd { margin: .15rem 0 0; overflow-wrap: anywhere; font-weight: 650; }
.section-nav { position: sticky; z-index: 20; top: 0; display: flex; gap: .4rem; margin: 0 0 1.25rem; padding: .7rem; overflow-x: auto; border: 1px solid var(--line); border-top: 0; border-radius: 0 0 .7rem .7rem; background: rgba(255,255,255,.95); box-shadow: 0 5px 18px rgba(20,45,70,.07); backdrop-filter: blur(10px); }
.section-nav a { flex: 0 0 auto; padding: .42rem .8rem; color: var(--navy); border-radius: .4rem; font-size: .9rem; font-weight: 750; text-decoration: none; }
.section-nav a:hover { background: #eaf2f8; }
.report-section { margin-block: 1.25rem; padding: clamp(1.1rem, 3vw, 2rem); border: 1px solid var(--line); border-radius: .9rem; background: var(--surface); box-shadow: var(--shadow); scroll-margin-top: 5rem; }
.section-heading { display: flex; justify-content: space-between; gap: 2rem; align-items: end; margin-bottom: 1.4rem; }
.section-heading h2, .provenance h2 { margin: 0; color: var(--navy); font-size: clamp(1.35rem, 3vw, 1.8rem); letter-spacing: -.02em; }
.section-heading > p { max-width: 36rem; margin: 0; color: var(--muted); font-size: .92rem; text-align: right; }
.section-kicker { color: #167665; }
.kpi-grid { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: .8rem; }
.kpi { min-height: 8.3rem; padding: 1rem; border: 1px solid var(--line); border-top: 4px solid var(--blue); border-radius: .65rem; background: #fbfcfe; }
.kpi--ok { border-top-color: var(--ok); }.kpi--warning { border-top-color: #d29616; }.kpi--error { border-top-color: var(--error); }.kpi--neutral { border-top-color: var(--neutral); }
.kpi__label { display: block; min-height: 2.5em; color: var(--muted); font-size: .77rem; font-weight: 750; letter-spacing: .025em; text-transform: uppercase; }
.kpi__value { display: block; margin-top: .55rem; color: var(--navy); font-size: 1.9rem; line-height: 1; font-variant-numeric: tabular-nums; }
.kpi__note { display: block; margin-top: .55rem; color: var(--muted); font-size: .75rem; }
.distribution { margin-top: 1.5rem; padding: 1.1rem; border-radius: .65rem; background: var(--surface-alt); }
.distribution__heading { display: flex; justify-content: space-between; gap: 1rem; align-items: baseline; }
.distribution h3 { margin: 0; font-size: 1rem; }.distribution__heading > span { color: var(--muted); font-size: .82rem; }
.distribution__bar { display: flex; height: .85rem; margin-block: .8rem; overflow: hidden; border-radius: 999px; background: #dce2e9; }
.distribution__segment { display: block; min-width: 2px; }.distribution__segment--ok, .legend-dot--ok { background: var(--ok); }.distribution__segment--warning, .legend-dot--warning { background: #ce8b00; }.distribution__segment--error, .legend-dot--error { background: var(--error); }.distribution__segment--neutral, .legend-dot--neutral { background: var(--neutral); }
.distribution__empty { width: 100%; background: #dce2e9; }
.distribution__legend { display: grid; grid-template-columns: repeat(4, 1fr); gap: .6rem 1.5rem; margin: 0; padding: 0; list-style: none; }
.distribution__legend li { display: grid; grid-template-columns: auto 1fr auto; gap: .5rem; align-items: center; color: var(--muted); font-size: .84rem; }
.distribution__legend strong { color: var(--ink); font-variant-numeric: tabular-nums; }.legend-dot { width: .65rem; height: .65rem; border-radius: 50%; }
.metric-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 1px; margin: 0; overflow: hidden; border: 1px solid var(--line); border-radius: .65rem; background: var(--line); }
.metric { display: flex; min-width: 0; min-height: 6rem; flex-direction: column; justify-content: space-between; gap: .6rem; padding: .9rem 1rem; background: white; }
.metric dt { color: var(--muted); font-size: .78rem; font-weight: 650; }.metric dd { margin: 0; color: var(--navy); font-size: 1.28rem; font-weight: 800; font-variant-numeric: tabular-nums; }
.metric__hint { display: block; font-size: .68rem; font-weight: 500; }.summary-tables { display: grid; grid-template-columns: repeat(3, minmax(0,1fr)); gap: 1rem; margin-top: 1.5rem; }
.summary-tables > section { min-width: 0; padding: 1rem; border: 1px solid var(--line); border-radius: .65rem; }.summary-tables h3 { margin: 0 0 .8rem; color: var(--navy); font-size: 1rem; }
.table-wrap { max-width: 100%; overflow-x: auto; }.compact-table, .country-table { width: 100%; border-collapse: collapse; }
caption { padding: 0 0 .5rem; color: var(--muted); font-size: .8rem; text-align: left; }
th, td { padding: .7rem .75rem; border-bottom: 1px solid var(--line); text-align: left; vertical-align: top; }
thead th { color: #425267; background: #f0f4f7; font-size: .72rem; letter-spacing: .035em; text-transform: uppercase; }
.compact-table tbody th { font-size: .82rem; font-weight: 600; overflow-wrap: anywhere; }.compact-table td { width: 5rem; text-align: right; font-variant-numeric: tabular-nums; }
.filters { display: grid; grid-template-columns: minmax(15rem, 1fr) minmax(11rem, .35fr) auto; gap: .8rem; align-items: end; margin-bottom: 1rem; padding: 1rem; border-radius: .65rem; background: var(--surface-alt); }
.field { display: flex; flex-direction: column; gap: .3rem; }.field label { color: #34455a; font-size: .78rem; font-weight: 750; }
input, select, button { min-height: 2.65rem; font: inherit; }input, select { width: 100%; padding: .55rem .7rem; color: var(--ink); border: 1px solid #9daaba; border-radius: .4rem; background: white; }
.button { padding: .55rem 1rem; color: white; border: 1px solid var(--navy); border-radius: .4rem; background: var(--navy); cursor: pointer; font-weight: 700; }.button:hover { background: #245274; }
.country-table-wrap { border: 1px solid var(--line); border-radius: .65rem; }.country-table { min-width: 980px; }.country-table caption { padding: .8rem; }.country-table tbody tr:hover { background: #f7fafc; }
.country-table tbody th { font-weight: 750; }.country-table td, .country-table tbody th { font-size: .82rem; }.country-table .num { text-align: right; font-variant-numeric: tabular-nums; }.filename { max-width: 15rem; overflow-wrap: anywhere; color: var(--muted); }.table-action { font-weight: 750; }
.badge { display: inline-flex; align-items: center; gap: .38rem; max-width: 100%; padding: .28rem .55rem; border-radius: 999px; font-size: .68rem; font-weight: 850; letter-spacing: .035em; white-space: nowrap; }
.badge__dot { flex: 0 0 auto; width: .44rem; height: .44rem; border-radius: 50%; background: currentColor; }.badge--ok { color: var(--ok); background: var(--ok-bg); }.badge--warning { color: var(--warning); background: var(--warning-bg); }.badge--error { color: var(--error); background: var(--error-bg); }.badge--neutral { color: var(--neutral); background: var(--neutral-bg); }
.empty-state { padding: 1.2rem; color: var(--muted); border: 1px dashed #aeb8c5; border-radius: .55rem; background: #fafbfd; text-align: center; }.country-table .empty-state { border: 0; }
.country-details { display: grid; gap: 1.2rem; }.country-card { padding: 1.25rem; border: 1px solid var(--line); border-left: 5px solid #7890a6; border-radius: .7rem; scroll-margin-top: 5rem; }.country-card[data-status="OK"] { border-left-color: var(--ok); }.country-card[data-status="WARNING"] { border-left-color: #ce8b00; }.country-card[data-status="ERROR"] { border-left-color: var(--error); }
.country-card__header { display: flex; justify-content: space-between; gap: 1rem; align-items: center; padding-bottom: 1rem; border-bottom: 1px solid var(--line); }.country-card__header h3 { margin: .12rem 0 0; color: var(--navy); font-size: 1.45rem; }.country-card__file { margin: 0; color: var(--muted); font-size: .78rem; overflow-wrap: anywhere; }
.country-card h4 { margin: 1.35rem 0 .65rem; color: var(--navy); font-size: 1rem; }.metric-grid--country { grid-template-columns: repeat(4, minmax(0,1fr)); }.metric-grid--country .metric { min-height: 5.5rem; }
.source-files { margin-top: 1rem; padding: .7rem .85rem; border: 1px solid var(--line); border-radius: .5rem; background: #fbfcfd; }.source-files summary, .technical-details summary { cursor: pointer; color: var(--navy); font-weight: 750; }.source-files dl { margin: .8rem 0 0; }.source-files dl div { display: grid; grid-template-columns: 10rem 1fr; gap: .7rem; padding-block: .35rem; }.source-files dt { color: var(--muted); font-size: .78rem; }.source-files dd { margin: 0; overflow-wrap: anywhere; font-size: .82rem; }
.anomaly-list > h4 { padding-top: .6rem; border-top: 1px solid var(--line); }.anomaly { margin-top: .85rem; padding: 1rem; border: 1px solid var(--line); border-top: 4px solid #ce8b00; border-radius: .55rem; background: #fff; }.anomaly--error { border-top-color: var(--error); }.anomaly__header { display: flex; flex-wrap: wrap; justify-content: space-between; gap: .7rem; align-items: start; }.anomaly__heading { display: flex; flex-wrap: wrap; gap: .55rem; align-items: center; }.anomaly__index { color: var(--muted); font-size: .7rem; font-weight: 750; text-transform: uppercase; }.anomaly__code { color: var(--muted); font-family: ui-monospace, SFMono-Regular, Consolas, monospace; font-size: .76rem; }.anomaly h5 { flex: 1 0 100%; margin: 0; color: var(--navy); font-size: 1.12rem; }.anomaly h6 { margin: 0 0 .5rem; color: #34475c; font-size: .77rem; letter-spacing: .025em; text-transform: uppercase; }
.anomaly-context { display: flex; flex-wrap: wrap; gap: .5rem 1.5rem; margin: .8rem 0; padding: .6rem .75rem; border-radius: .45rem; background: var(--surface-alt); }.anomaly-context div { display: flex; gap: .4rem; }.anomaly-context dt { color: var(--muted); font-size: .78rem; }.anomaly-context dd { margin: 0; font-size: .8rem; font-weight: 700; overflow-wrap: anywhere; }
.comparison { display: grid; grid-template-columns: 1fr 1fr; gap: .8rem; margin-top: .85rem; }.comparison section { min-width: 0; }.value { min-height: 4rem; max-height: 16rem; margin: 0; padding: .75rem; overflow: auto; color: #26384a; border: 1px solid var(--line); border-radius: .4rem; background: #f5f7f9; font: .8rem/1.45 ui-monospace, SFMono-Regular, Consolas, monospace; white-space: pre-wrap; overflow-wrap: anywhere; }.value--empty { color: var(--muted); font-family: inherit; font-style: italic; }
.anomaly-columns { display: grid; grid-template-columns: 1fr 1.2fr; gap: 1rem; margin-top: 1rem; }.anomaly-columns section { min-width: 0; padding: .8rem; border: 1px solid var(--line); border-radius: .45rem; }.anomaly-columns ul { margin: .2rem 0 0; padding-left: 1.2rem; }.anomaly-columns li + li { margin-top: .3rem; }
.dependencies dl { margin: 0; }.dependencies dl > div { display: grid; grid-template-columns: minmax(9rem, .5fr) 1fr; gap: .6rem; padding-block: .35rem; border-bottom: 1px solid #edf0f4; }.dependencies dt { color: var(--muted); font-size: .78rem; }.dependencies dd { margin: 0; font-size: .82rem; font-weight: 650; }.chips { display: flex; flex-wrap: wrap; gap: .25rem; }.chip { display: inline-block; padding: .14rem .4rem; border-radius: .3rem; color: #345068; background: #eaf0f5; font: .72rem ui-monospace, SFMono-Regular, Consolas, monospace; overflow-wrap: anywhere; }.dependency-note { margin: .6rem 0 0; color: var(--warning); font-size: .78rem; }
.recommendation { margin-top: 1rem; padding: .85rem 1rem; border-left: 4px solid var(--blue); background: #edf6fc; }.recommendation p { margin: 0; }.callout { margin-top: 1rem; padding: .8rem 1rem; border: 1px solid var(--line); border-left: 4px solid var(--neutral); border-radius: .4rem; background: var(--surface-alt); }.callout strong { color: var(--navy); }.callout p { margin: .25rem 0 0; }.callout--error { border-left-color: var(--error); background: var(--error-bg); }.callout--ok { border-left-color: var(--ok); background: var(--ok-bg); }.callout--uncertain { border-left-color: #ce8b00; background: var(--warning-bg); }
.technical-details { margin-top: .8rem; }.technical-details pre { max-height: 20rem; padding: .8rem; overflow: auto; border-radius: .4rem; color: #dfeaf3; background: #17283a; font-size: .76rem; white-space: pre-wrap; overflow-wrap: anywhere; }.back-link { display: inline-block; margin-top: 1rem; font-size: .82rem; font-weight: 700; }
.muted { color: var(--muted); }.provenance dl { margin: 1rem 0 0; }.provenance dl div { display: grid; grid-template-columns: 10rem 1fr; gap: .8rem; padding: .55rem 0; border-top: 1px solid var(--line); }.provenance dt { color: var(--muted); font-size: .82rem; }.provenance dd { margin: 0; overflow-wrap: anywhere; font-family: ui-monospace, SFMono-Regular, Consolas, monospace; font-size: .8rem; }
footer { margin-top: 2rem; padding-block: 2rem; color: #c9d7e4; background: var(--navy); font-size: .82rem; }.sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip: rect(0,0,0,0); white-space: nowrap; border: 0; }
[hidden] { display: none !important; }
@media (max-width: 1000px) { .kpi-grid { grid-template-columns: repeat(3, 1fr); }.metric-grid, .metric-grid--country { grid-template-columns: repeat(2, 1fr); }.summary-tables { grid-template-columns: 1fr 1fr; }.summary-tables > section:last-child { grid-column: 1 / -1; } }
@media (max-width: 720px) { .shell { width: min(100% - 1rem, 1180px); }.hero__inner { grid-template-columns: 1fr; gap: 1.5rem; padding-block: 2.2rem; }.section-heading { display: block; }.section-heading > p { margin-top: .5rem; text-align: left; }.kpi-grid { grid-template-columns: repeat(2, 1fr); }.distribution__legend { grid-template-columns: 1fr 1fr; }.filters { grid-template-columns: 1fr; }.summary-tables { grid-template-columns: 1fr; }.summary-tables > section:last-child { grid-column: auto; }.comparison, .anomaly-columns { grid-template-columns: 1fr; }.source-files dl div, .provenance dl div { grid-template-columns: 1fr; gap: .15rem; } }
@media (max-width: 440px) { .report-section { padding: .85rem; border-radius: .55rem; }.kpi-grid, .metric-grid, .metric-grid--country { grid-template-columns: 1fr; }.distribution__legend { grid-template-columns: 1fr; }.country-card__header { align-items: start; }.section-nav { margin-inline: -.5rem; border-radius: 0; }.dependencies dl > div { grid-template-columns: 1fr; gap: .1rem; } }
@media print { @page { size: A4; margin: 12mm; } :root { font-size: 10.5pt; } body { background: white; }.shell { width: 100%; }.hero { color: var(--ink); background: white; border-bottom: 2px solid var(--navy); }.hero__inner { padding-block: 1rem; }.hero__summary, .run-meta dt { color: var(--muted); }.run-meta { border-color: var(--line); background: white; }.section-nav, .filters, .back-link, footer { display: none !important; }.report-section { margin: .7rem 0; padding: .8rem; border: 1px solid #bbb; box-shadow: none; break-inside: avoid; }.country-card { break-before: page; break-inside: auto; }.anomaly, .kpi, .metric, .summary-tables > section { break-inside: avoid; }.table-wrap { overflow: visible; }.country-table { min-width: 0; font-size: 7.2pt; }.country-table th, .country-table td { padding: .3rem; }.kpi-grid { grid-template-columns: repeat(3, 1fr); }.metric-grid, .metric-grid--country { grid-template-columns: repeat(4, 1fr); }.summary-tables { grid-template-columns: repeat(3, 1fr); }.summary-tables > section:last-child { grid-column: auto; } [hidden] { display: block !important; } tr[hidden] { display: table-row !important; } #country-table-empty, #detail-empty { display: none !important; } details > * { display: block !important; } }
"""
