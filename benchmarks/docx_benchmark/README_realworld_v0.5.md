# AVA DOCX Benchmark v0.5 — Procès-verbaux

Extension de la v0.4, à fusionner dans `benchmarks/docx_benchmark/` sans supprimer les anciennes fixtures ni modifier `ava.py` ou `valves.json`. Les deux modèles et cinq sources sont originaux et fictifs, inspirés de la structure fonctionnelle d'un modèle de procès-verbal administratif. Aucun fichier institutionnel, logo HERMES ou donnée du PV transmis n'est inclus. Les modèles sont des DOCX, non des DOTX, conformément au contrat actuel du benchmark. Un modèle comporte un ordre du jour préstructuré; l'autre reproduit la logique générique du modèle vierge. Les quatre tableaux introductifs sont dimensionnés pour les données du scénario (contrairement à deux tableaux du modèle original, qui ne contiennent qu'une ligne d'exemple); l'annexe conserve 25 lignes utiles et six colonnes. La pagination peut évoluer.

## Vérification CPU

```bash
python benchmark.py validate --extra --stress --qualification --realworld
python selftest_realworld.py
python selftest_pv.py
python run_benchmark.py --suite realworld-pv --list
```

## Exécution

```bash
source .venv/bin/activate
source ~/.config/ava/benchmark.env
python run_benchmark.py --suite realworld-pv --run-dir runs/v6.0.0-realworld-pv-trace
```

- `full`: 118 (historique, inchangé)
- `realworld-boreal`: 10 (RW-001 à RW-010)
- `realworld-pv`: 11 (RW-011 à RW-021)
- `realworld`: 21 (les deux familles)
- `full-expanded`: 139

Toutes les nouvelles tâches sont positives, intention fill_template. Les sources sont envoyées séparément via `reference_file_ids`, ou via `source_text`. Aucun plan interne du moteur n'est demandé ni évalué. Les 128 anciennes entrées publiques, leurs oracles et les empreintes de leurs fixtures sont conservés. Ne pas régénérer les fixtures lors d'une comparaison: les empreintes ZIP changeraient. Les scripts de génération sont fournis pour la reproductibilité de la construction logique, pas pour être lancés au runtime.

| ID | Niveau | Tâche |
|---|---:|---|
| RW-011 | 1 | Onze champs de couverture, le reste inchangé |
| RW-012 | 2 | Quatre tableaux introductifs |
| RW-013 | 2 | Huit mandats dans l'annexe paysage |
| RW-014 | 3 | Participants, absents, cinq décisions en puces et prochaine réunion |
| RW-015 | 3 | PV intégral sur instructions explicites |
| RW-016 | 4 | PV intégral depuis source_text |
| RW-017 | 4 | PV intégral depuis un DOCX consolidé |
| RW-018 | 5 | PV intégral à partir de trois DOCX |
| RW-019 | 3 | Couverture et présences; référence non validée à confirmer |
| RW-020 | 5 | Quatre DOCX: rectificatif prioritaire, date cible, effectif, délai et nouveau mandat |
| RW-021 | 5 | Modèle vierge à ordre du jour générique: construire cinq rubriques, remplir le PV et conserver la numérotation native |

## Évaluation

Les contrôles portent sur l'issue documentaire: validité du package, titres, hiérarchie, présence de numérotation native, géométrie des sections, tableaux et cellules (y compris lignes vides et dates de liquidation), en-têtes/pieds de page, valeurs de couverture, participants/absents et décisions en paragraphes de liste. Les décisions et mandats doivent reprendre les formulations fournies, comme demandé explicitement. Les contrôles des échanges reposent sur des indices lexicaux localisés, non sur une preuve sémantique exhaustive. La continuité visuelle de la numérotation, la non-invention dans les passages libres et la qualité visuelle nécessitent une revue humaine. Les résultats sont NEEDS_REVIEW lorsque les contrôles passent. Les auto-tests CPU vérifient des références construites indépendamment du moteur et détectent un modèle inchangé et une date de liquidation inventée pour chaque cas. Aucune inférence GPU n'a été effectuée. Les deux modèles et cinq sources ont été rendus avec LibreOffice, non Microsoft Word.
