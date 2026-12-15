> Document historique du corpus v0.1. Pour le kit GPU v0.2, suivre README.md; les fixtures sont livrées et les extensions sont ajoutées. Ne pas appliquer les instructions d’installation historiques à ce kit.

# AVA Bench 0.1 — corpus de développement

## Objectif

100 scénarios principaux, 20 par niveau L0–L4, et 4 scénarios de stress optionnels L5. Corpus de développement indépendant du langage AVA, conçu avant la stabilisation du DSL. Pas un score de v5.9.1 : aucune exécution AVA/LLM de ces tâches n'a été effectuée. La matrice n'est pas une couverture exhaustive de Word ni une preuve de correction.

Les deux DOCX utilisateur sont les fixtures L0. Les autres sont des documents administratifs **fictifs et synthétiques** ; ils simulent notes, procès-verbaux, budget, modèle de formulaire, modèle de style, rapport avec image et annexe paysage, protocole bilingue, document révisé, dossier de consultation et rapport annuel. Ils ne constituent pas des documents administratifs authentiques. La fixture optionnelle stress600 possède 300 paires insertion/suppression, 20 tableaux et 20 commentaires. Les sources originales ne sont pas redistribuées dans ce kit. Les prompts de test contiennent quelques exemples tirés de ces sources : contrôler les données avant une publication publique du benchmark.

## Contenu

- `cases.psv` : 100 instructions distinctes avec cinq intentions attendues, mode de suivi, fichiers, classe positive/négative, critères de correction et sous-ensemble de checks automatiques.
- `stress.psv` : 4 cas de charge, hors score principal.
- `manifest.json` : catalogue machine-readable, 100 cas ; `manifest_stress.json` inclut les 4 extensions.
- `generate_fixtures.py` : générateur indépendant d'AVA ; construit les DOCX à partir de contenus explicites, sans LLM. Aucun document confidentiel externe n'est utilisé.
- `name_spans.json` : annotations de 19 et 90 noms sur les deux originaux, positionnées par paragraphe et contrôlées par SHA-256. Ces annotations sont des premières références manuelles, à faire relire avant gel officiel.
- `benchmark.py` : vérification des fixtures, export des entrées isolées, évaluateur de premier niveau (ZIP/XML, relations, texte, XPath, suivi, comparaison exacte pour les cas de noms).
- `CONTEXT.md` : contexte de reprise compact, périmètre, méthode et principaux résultats attendus.
- `review_template.json` : formulaire machine-readable de validation humaine, jamais remis au solveur.
- `validation_initiale.json` : inventaire structurel de la génération réalisée et contrôles effectués ; les SHA-256 des DOCX synthétiques changent potentiellement lors d'une régénération (métadonnées ZIP).

## Exécution locale

Python 3.10+, `python-docx==1.2.0`, `lxml`, `Pillow`. Aucune dépendance additionnelle de production pour AVA.

```bash
python -m pip install python-docx==1.2.0 lxml Pillow
python generate_fixtures.py --anon1 '/chemin/test-anon1(7).docx' --anon2 '/chemin/test-anon2(3).docx' --stress
python benchmark.py validate --stress
python benchmark.py export --stress
```

Omettre `--stress` pour le benchmark principal. Les fichiers générés se trouvent dans `fixtures/`. `solver_inputs/AVA-001/task.json` et les fichiers voisins sont les seules entrées à remettre au système testé. L'export ne contient ni l'oracle ni le label d'intention. Ne pas donner à un LLM le manifeste complet, ce README, les annotations, les résultats précédents ou les autres cas durant une évaluation aveugle. Pour un test sur l'interface actuelle AVA, appliquer les mêmes préférences de suivi que dans task.json ; l'intention peut être fournie pour un test contrôlé ou inférée par le système pour un test de bout en bout (annoncer lequel). Les labels d'intention sont du côté évaluateur. Ordre de `inputs`: document à modifier puis modèle/référence pour edit/transfer/fill, modèle de style en premier pour new_from_style, références libres et médias pour new_document.

Résultat attendu : `predictions/<id>/pred.docx` pour un succès. Si absence de résultat, écrire `response.json` avec `status` parmi `REFUSED`, `UNSUPPORTED`, `TIMEOUT`, `ERROR`, `NO_OP` et une explication + traces pertinentes. Une sortie intermédiaire modifiée n'est jamais une réussite. Pour les cas négatifs, une vérification humaine des traces est obligatoire. AVA-020 admet un no-op vérifié ou un retour d'absence ; AVA-080 et AVA-099 admettent une demande de clarification sans mutation. Les refus corrects des cas négatifs et les tâches positives réussies doivent être rapportés séparément.

```bash
python benchmark.py evaluate --predictions predictions --reviews reviews.json --out results.json
```

Ajouter `--stress` seulement si les 104 cas sont attendus. Copier `review_template.json` en `reviews.json` et renseigner `status` PASS/FAIL, `reviewer`, `evidence` pour les critères non automatisés après revue indépendante. Le runner n'accorde **jamais** PASS sur les seuls checks automatiques ; `NEEDS_REVIEW` demeure si aucun avis documenté. Le score strict est PASS / nombre attendu, y compris manquants, erreurs, refus injustifiés, non pris en charge et cas non revus. Aucun résultat ne doit être exclu a posteriori. Un échec des checks automatiques ne peut pas être converti en PASS par le fichier de revue ; corriger un oracle erroné via une version de benchmark distincte, pas au milieu d'une campagne. Les checks automatiques ne constituent pas une validation normative ECMA-376 ; ils couvrent un sous-ensemble des postconditions. Les contrôles effectifs de styles/héritage, préservation hors cible, révisions historiques, acceptation/rejet, disposition native et exactitude sémantique restent généralement manuels ou à automatiser. Le fichier review_template est un formulaire, pas une preuve indépendante.

## Trois campagnes complémentaires

1. **ENGINE** : plan oracle écrit indépendamment du LLM, dans la grammaire stabilisée ; exécution AVA sans LLM. Enregistrer schéma, plan, actions compilées, état initial, sortie, diagnostics. Mesure le plafond du moteur et sa composabilité. Les plans oracle ne sont pas fournis dans v0.1, car le langage cible reste à formaliser.
2. **PLAN-ONLY** : LLM reçoit uniquement instruction, rôle des fichiers si explicitement fourni, projection réellement utilisée par AVA, documentation/schéma de la grammaire et budget. Il répond uniquement en langage typé, sans accès à Python/OOXML, sans oracles, sans feedback de l'exécuteur. Le même moteur exécute le plan ; comparer validité syntaxique et résultat. GPT-6.2 peut être un candidat dans une nouvelle session isolée, pas un juge de ses propres réponses. La session qui a créé les tâches connaît les oracles ; elle ne peut pas être une mesure indépendante. La grammaire n'étant pas stabilisée, ce track n'est pas exécuté ici. Pas d'inférence sur les performances du 160B.
3. **E2E** : pipeline OpenWebUI complet, acquisition/intentions, contexte adaptatif, appels LLM, compilation/réparation/exécution et publication. Enregistrer toutes les métriques sans contenu confidentiel inutile. Comparer E2E à ENGINE et PLAN-ONLY sur les mêmes tâches et fichiers gelés. Tests répétés à paramètres fixes ; si comparaison entre modèles, utiliser exactement le même sous-ensemble, budgets et politiques de refus. Rapporter modèle/checkpoint, quantification, backend, température, contexte en tokens, 256000 octets comme plafond de projection (pas comme nombre de tokens), sorties, appels, latence, réparations et taille de document.

## Oracles à renforcer avant benchmark officiel

- Validation native Word : Office / Open XML SDK en environnement de test séparé ; OOXML statique ne garantit pas le rendu. Diff d'objets et propriétés, pas d'égalité binaire du DOCX.
- Préservation : inventaire des éléments hors cible et relations, comparaison par identité/ligne de filiation, conservation styles/objets/annotations, pas seulement compteurs. Accepter/rejeter uniquement les nouvelles révisions dans une copie indépendante, comparer l'état attendu. Ne pas traiter une suppression suivie comme anonymisation définitive.
- Composition : lier les cas composés à leurs opérations atomiques ; vérifier effets intermédiaires quand disponibles, conflits, références périmées et atomicité. Générer ensuite des séquences par propriétés via Hypothesis. Les tâches structurées sont proposées indépendamment du support actuel (pas de suppression des cas difficiles).
- Couverture restante : notes natives, champs et sommaires, signets, contrôles de contenu, tableaux à fusions avancées, révisions imbriquées/déplacements, protection avec verrouillage, grands documents réels, scénarios impliquant plus de deux sources, images ancrées et multi-langues. Le benchmark initial vise les tâches bureautiques courantes, pas toutes ces variantes. Ajouter corpus réel anonymisé et validé par des humains autorisés, et un lot tenu secret pour mesure non contaminée.
- Gel : versionner données, oracles, configuration et SHA-256 des fichiers réellement utilisés ; vérifier les préconditions de chaque cas ; effectuer une revue Word de toutes les fixtures et sorties de référence ; établir une exécution humaine ou de référence indépendante avant mesure officielle. Les fixtures de ce kit ont été générées et contrôlées structurellement, mais pas toutes rendues et contrôlées visuellement dans Word.

## Sources méthodologiques

- Microsoft Research, WordEval (642 cas : 546 atomiques et 96 composés, vérification par objets Word) : https://github.com/microsoft/WordEval ; https://arxiv.org/abs/2611.10475. Protocole d'export séparant entrée et oracle, score incluant les manquants. Aucun cas WordEval n'est copié dans ce kit. Utiliser leur corpus séparément pour une comparaison externe, selon sa licence et ses exigences Windows/Word.
- Hypothesis, tests de machines à états : https://hypothesis.readthedocs.io/en/latest/stateful.html. Extension future pour générer des suites de transformations valides/invalides, pas un module déjà exécuté ici.

Ce kit est un point de départ versionné et reproductible. Les attentes sont délibérément parfois supérieures aux capacités d'AVA 5.9.1, afin de distinguer les opérations non prises en charge des défauts techniques et des erreurs LLM.
