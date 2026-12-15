# AVA Benchmark v0.3 — qualification par tâches

Extension incrémentale à déposer dans `benchmarks/docx_benchmark/`. Conserver la baseline v0.2 et le moteur v5.9.1. L'archive ne contient pas `ava.py`, ni les résultats historiques, ni les documents originaux anonymisés. Les 112 entrées publiques et les 17 empreintes préexistantes sont inchangées; 6 nouvelles tâches et 3 DOCX synthétiques sont ajoutés. `--suite core` (100), `extended` (108), `stress` (4), `all` (112) gardent leur sens historique. `qualification` sélectionne les 6 nouvelles tâches; `full` sélectionne 118 tâches. `--cases` permet une sélection manuelle. Le corpus est versionné 0.3.

## Contrôles sans GPU

```bash
python benchmark.py validate --extra --stress --qualification
python selftest_qualification.py
python run_benchmark.py --suite qualification --list
python audit_task_outputs.py runs/v5.9.1-baseline --out runs/audit-v5.9.1-14-taches.json
```

Les 6 références de l'autotest sont construites indépendamment du moteur dans un dossier temporaire. Les 6 mutations ciblées et les 6 sources inchangées doivent être détectées. Les références ne sont pas transmises au solveur. L'audit complémentaire vérifie 14 tâches historiques sur leurs sorties existantes, sans modifier la baseline, sans appeler le modèle. Il ne constitue pas une revue complète; les couleurs héritées via thèmes, styles de tableau complexes, contenu sémantique et présentation peuvent exiger une revue humaine. Les contrôles de la suite historique restent inchangés pour préserver la comparabilité; l'audit supplémentaire est distinct.

## Campagne supplémentaire (séquentielle)

```bash
source ~/.config/ava/benchmark.env
python run_benchmark.py --cases EXTRA-001,EXTRA-002,EXTRA-003,EXTRA-004,EXTRA-005,EXTRA-006,EXTRA-007,EXTRA-008,STRESS-001,STRESS-002,STRESS-003,STRESS-004 --run-dir runs/v5.9.1-extra-stress
python run_benchmark.py --suite qualification --run-dir runs/v5.9.1-qualification
```

Ne pas relancer `generate_fixtures.py` ni `generate_qualification.py` ou `build_inputs.py` sur la VM : les fichiers et leurs empreintes sont gelés. Les générateurs servent uniquement à fabriquer une nouvelle version volontairement. Les évaluateurs ne lisent ni plan, ni logs, ni code AVA pour juger le résultat. Le runner direct renseigne encore les paramètres publics AVA (notamment l'intention et les rôles des pièces); cela ne teste pas la sélection de l'outil ou de l'intention par OpenWebUI. `python benchmark.py export --extra --stress --qualification --out solver_inputs` exporte les tâches en vue indépendante, mais les cas EXTRA avec texte source/consigne séparée nécessitent également les informations de `inputs.json` pour une reproduction complète.

## Limites

Le dossier de qualification est synthétique, répétitif, de 12 pages vérifiées par rendu LibreOffice, 2 952 mots de corps et 12 tableaux. Ce n'est pas un document administratif authentique de 100 pages. Les contrôles supplémentaires vérifient le texte, les tableaux, certains styles effectifs, les champs, les pages explicites et les vues de révision; ils ne constituent ni un validateur complet d'OOXML ni un test visuel dans Microsoft Word. Des variantes équivalentes de styles/thèmes/champs peuvent demander une revue. Les contrôles restants du corpus historique doivent être audités. Ne pas transformer `NEEDS_REVIEW` en `PASS` sans preuve. Aucune inférence réelle n'a été exécutée pour valider cette extension.
