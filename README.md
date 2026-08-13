# Validateur Excel POPS

Cet outil compare automatiquement les classeurs POPS envoyés aux pays avec
les versions reçues. Il produit un diagnostic opérationnel en français en
privilégiant les anomalies racines (structure, logique Excel, valeurs KPI
préremplies) au lieu d'afficher un simple diff cellule par cellule.

## Installation

Python 3.10 ou plus récent est requis.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e .
```

L'unique dépendance d'exécution est `openpyxl` 3.1 ou plus récent.

## Structure attendue

```text
data/
├── sent/
│   ├── Country_A.xlsx
│   └── Country_B.xlsx
└── received/
    ├── Country_A.xlsx
    └── Country_B.xlsx
```

Les fichiers sont appariés automatiquement par nom, sans tenir compte de la
casse. Les fichiers temporaires Excel (`~$...xlsx`) sont ignorés. Une collision
de noms n'est jamais résolue silencieusement.

## Exécution

Avec les répertoires par défaut :

```powershell
.\.venv\Scripts\pops-validator.exe
```

Ou directement comme module :

```powershell
.\.venv\Scripts\python.exe -m pops_validator `
  --sent-dir data/sent `
  --received-dir data/received `
  --output-dir output `
  --kpi-sheet KPIs
```

Le dossier de sortie contient :

- `report.html` : rapport autonome, lisible dans tout navigateur récent, imprimable, et dont le contenu reste accessible sans JavaScript ;
- `results.json` : résultat complet et structuré ;
- `countries.csv` : une ligne de métriques par pays ;
- `anomalies.csv` : une ligne par anomalie racine.

Les CSV sont destinés aux traitements machine : encodage UTF-8 et séparateur
virgule. Dans un Excel configuré en français, utilisez l'import de données en
précisant ces deux paramètres.

## Règles principales

- `0` envoyé puis valeur non nulle reçue dans KPIs : saisie attendue, pas une anomalie ;
- valeur KPI préremplie non nulle modifiée ou supprimée : avertissement ;
- ligne ou colonne de la zone KPI, ou feuille attendue supprimée : erreur structurelle ;
- formule supprimée, remplacée ou matériellement modifiée : erreur ;
- nouvelle erreur `#REF!`, nom/table modifié ou lien externe ajouté : erreur ;
- les effets plausiblement causés par un changement structurel KPI sont
  rattachés à cette anomalie racine.

Le graphe de dépendances est construit à partir du classeur envoyé. Les
références A1, les plages, les noms définis simples et les références
structurées explicites (`Table[Colonne]`) sont pris en charge. Les formules
dynamiques (`INDIRECT`, `OFFSET`), références 3D et références structurées
relatives (`[@Colonne]` sans nom de table) ne sont pas reconstruites : le
rapport conserve alors les faits observables sans prétendre à une causalité
certaine.

## Tests

```powershell
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\python.exe -m pytest
```

L'outil ne sauvegarde jamais les classeurs d'entrée. `openpyxl` ne recalcule
pas les formules ; l'analyse porte sur leur logique textuelle et les erreurs
déjà enregistrées dans les fichiers.

Le code de sortie `0` signifie que l'analyse et les exports ont réussi ; il ne
signifie pas que tous les classeurs sont conformes. Utilisez les statuts du JSON
ou des CSV pour une intégration décisionnelle.
