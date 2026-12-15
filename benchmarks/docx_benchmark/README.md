# AVA GPU Bench v0.2 — campagne réelle via l'interface publique

Kit autonome pour Python 3.12 sur Linux. Il teste **le code AVA réellement distribué**, sans remplacer le planificateur, l'analyse sémantique, le compilateur ou l'exécuteur. Le seul adaptateur est un serveur HTTP loopback temporaire par cas, simulant le transport des fichiers OpenWebUI. Aucun accès à une instance OpenWebUI ou à un compte utilisateur réel n'est nécessaire. La recherche RAG traitée est indisponible dans cet adaptateur : AVA utilise son propre fallback DOCX. Pas de test de la persistence des chats ni du choix des arguments par l'orchestrateur externe.

## 1. Installation

```bash
unzip AVA_GPU_Bench_v0.2.zip
cd AVA_GPU_Bench
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python benchmark.py validate --extra --stress
```

Aucun paquet CUDA / PyTorch n'est installé : l'inférence utilise un serveur existant qui doit déjà charger le modèle sur GPU. Le code AVA utilise une API compatible OpenAI, par exemple vLLM, et envoie notamment `chat_template_kwargs.enable_thinking`, `/no_think` et `max_tokens`. Il faut un backend compatible avec ces paramètres. Si LibreOffice est installé, AVA peut demander des pages visuelles au modèle dans certains cas; PyMuPDF est inclus, mais LibreOffice est facultatif et n'est pas installé automatiquement. Garder les mêmes conditions de rendu pour les comparaisons.

## 2. Configuration du modèle

Exemple **si** le serveur écoute localement sur le port 8000, avec l'API `/v1` :

```bash
curl -fsS http://127.0.0.1:8000/v1/models
export AVA_LLM_BASE_URL=http://127.0.0.1:8000/v1
export AVA_LLM_MODEL='ID-exact-du-modele-servi'
# Uniquement si le serveur exige une clé, la saisir sans l'inscrire dans l'historique :
# read -rsp 'API key: ' AVA_LLM_API_KEY; export AVA_LLM_API_KEY; echo
python run_benchmark.py --check-only
```

La clé reste une variable d'environnement; si elle est absente, AVA reçoit un token non secret `EMPTY` (nécessaire pour que la version 5.9.1 choisisse l'endpoint direct). Ne jamais mettre une clé dans l'URL, le JSON ou la commande. L'URL est configurable; ne la diriger que vers un serveur autorisé à traiter les documents. Le préflight fait une vraie requête de 64 tokens; il vérifie le transport, pas la capacité maximale du contexte ou du modèle. Si le backend nécessite une autre configuration, adapter le serveur plutôt que falsifier les réponses ou modifier le moteur de benchmark.

`valves.json` fixe les paramètres communs : température 0,2, thinking désactivé, plafonds de contexte 256000 octets, sortie maximale 30000 tokens (défaut v5.9.1), délai HTTP 600 s. Les budgets en octets ne sont pas des tokens. Vérifier que la fenêtre du serveur permet le prompt + la réserve de sortie, et ajuster `llm_max_tokens` si nécessaire **avant** la comparaison. Garder le même profil pour toutes les versions. Le réglage DEBUG collecte des métriques filtrées; TRACE est facultatif et expose contenu/plan, donc ne pas l'activer sur des données sensibles sans autorisation.

## 3. Lancer une campagne

```bash
# Vérification rapide : 16 appels publics, pas de stress600
python run_benchmark.py --suite smoke --run-dir runs/v5.9.1-smoke
# 100 scénarios initiaux : chaque cas repart des fichiers d'origine
python run_benchmark.py --suite core --run-dir runs/v5.9.1-core
# 108 cas : 100 initiaux + 8 extensions courtes
python run_benchmark.py --suite extended --run-dir runs/v5.9.1-extended
# 4 cas de stress séparés, avec 600 révisions
python run_benchmark.py --suite stress --run-dir runs/v5.9.1-stress
# Tout (112 cas)
python run_benchmark.py --suite all --run-dir runs/v5.9.1-all
# Rejouer une sélection dans une nouvelle campagne
python run_benchmark.py --cases AVA-005,AVA-045,EXTRA-004 --run-dir runs/retest
```

`--list` affiche les cas d'une sélection sans requête au modèle. Chaque scénario utilise un processus Python distinct, une instance `Tools()` neuve, une session fichier locale neuve, et exactement un appel public `await tools.docx_generator(**arguments, ...)`. AVA peut effectuer plusieurs appels LLM internes; aucune réponse n'est mise en cache par le benchmark et aucun plan oracle ne lui est fourni. Séquentiel par défaut pour limiter la concurrence GPU. Délai maximal par scénario : 2400 s, modifiable avec `--case-timeout`. Un dépassement est `TIMEOUT`; le worker local est arrêté, mais le serveur d'inférence peut terminer une requête déjà reçue. Ctrl-C enregistre le cas interrompu et les cas restant manquants. Pas de reprise automatique ni de relance cachée : utiliser `--cases` pour un nouveau run ciblé. Les dossiers de résultats ne sont jamais écrasés. Un run complet peut prendre du temps selon le débit de la VM.

## 4. Remplacer le code (seul fichier moteur à changer)

```bash
cp /chemin/AVA_DOCX_Generator_v5.9.2.py ava.py
python run_benchmark.py --suite core --run-dir runs/v5.9.2-core
# Ou conserver le fichier courant et fournir un autre moteur :
python run_benchmark.py --engine /chemin/AVA_v5.10.py --suite core --run-dir runs/v5.10-core
```

Lanceur compatible avec la signature publique `Tools.docx_generator` et les Valves de 5.9.1. Il vérifie les paramètres publics et la configuration avant de lancer le run; une future version qui rompt cette interface nécessite un adaptateur/configuration explicite. L'empreinte SHA-256 et une copie du code exact sont enregistrées dans chaque run. Le fichier `ava.py` fourni est **strictement identique** à la version 5.9.1 transmise. Les budgets 256000 sont appliqués par configuration, pas en modifiant le moteur.

## 5. Organisation et gel des entrées

```
AVA_GPU_Bench/
  ava.py                  # moteur interchangeable
  inputs.json             # 112 kwargs publics explicites, UUID fichier stables
  valves.json             # configuration commune (sans clé)
  fixtures/               # 15 DOCX réels et 2 PNG, livrés prêts à utiliser
  run_benchmark.py        # exécution publique et transport fichier
  requirements.txt       # dépendances Python
  benchmark.py           # oracles indépendants
  cases.psv               # 100 scénarios originaux, oracle 076 corrigé
  cases_v0.1_original.psv # historique original inchangé
  extra.psv / stress.psv  # 8 extensions / 4 stress
  name_spans.json        # annotations indépendantes
  review_template.json   # revue humaine à remplir
  build_inputs.py        # uniquement pour modifier volontairement le corpus
  generate_fixtures.py   # génération historique, pas nécessaire pour lancer
  runs/                  # résultats locaux (créés au lancement)
```

`inputs.json` contient uniquement le catalogue des fichiers et leurs hashes, puis chaque ID de cas, son niveau et son objet `arguments` prêt pour la fonction publique. Tous les paramètres publics (y compris les valeurs vides, les listes, et `null` pour suivi hérité) sont présents. Les UUID pointent vers les fichiers dans `fixtures/`; le lanceur fournit les paramètres injectés par OpenWebUI. La seule instruction rédactionnelle additionnelle est explicitement enregistrée pour les extensions qui la testent. Les cas `fill_template` reçoivent le modèle comme `template_file_id` et les autres documents comme références; `transfer_style` reçoit la source et le modèle; `new_from_style` reçoit le modèle; `new_document` reçoit uniquement références, texte et médias selon le cas. Ne pas régénérer les fixtures ni `inputs.json` lors d'un changement de moteur. Les SHA-256 des fixtures sont contrôlés avant lancement. Les oracles ne sont ni dans les arguments ni envoyés au modèle.

Les 100 cas principaux sont conservés, avec une seule correction de l'oracle erroné AVA-076 (note de fin, non paragraphe de corps), sans changer sa demande. Les 8 cas supplémentaires testent source_text, références multiples, image jointe, édition préalable au transfert, liste simple sur un DOCX court, langue allemande et deux validations d'entrées obligatoires. Les 14 DOCX hors stress contiennent chacun de 6 à 691 mots de corps (hors en-têtes); stress600 contient environ 3297 mots et 600 révisions. Les deux documents fournis par l'utilisateur sont inclus à l'identique; les autres documents sont synthétiques. **Kit interne**, vérifier l'autorisation avant toute diffusion, notamment les deux originaux avec noms et les traces. Aucun document officiel d'un autre canton n'est inclus.

## 6. Lire les résultats

```
runs/v5.9.1-core/
  ava.py, inputs.json, config.json, pip-freeze.txt, oracles.json
  summary.csv, summary.json, evaluation.json, selected_ids.json
  review_template.json
  predictions/AVA-001/
    input.json, response.json, console.log, events.json, file_transport.json
    pred.docx, uploads/  # uniquement si publication observée
```

`summary.csv` : statut d'exécution (`PRODUCED`, `REFUSED`, `ERROR`, `TIMEOUT`, `MISSING`), statut de correction, code AVA, durée, métriques LLM issues des événements natifs AVA, tokens si le serveur les fournit. Un champ vide n'est pas zéro. `PRODUCED` n'est pas PASS. Les erreurs/refus ne sont pas nécessairement attribuables au LLM ou au moteur sans analyse des traces. `evaluation.json` contient les contrôles ZIP/XML/relations, critères textuels, XPath, suivi, annotations de noms, et contrôles de transfert (texte accepté/rejeté, signatures de révisions, commentaires, images, sauts de page, orientation explicitement demandée). Ces checks sont partiels, non une validation ECMA-376 ni une revue visuelle Word. Une réussite de tous les checks est `NEEDS_REVIEW`, pas `PASS`; le score strict reste conservateur.

Pour valider les exigences restantes, copier le template du run dans `reviews.json`, renseigner `status` PASS/FAIL, `reviewer` et `evidence` (sans changer les critères), puis :

```bash
cp runs/v5.9.1-core/review_template.json runs/v5.9.1-core/reviews.json
# Editer reviews.json après ouverture Word et revue indépendante.
python run_benchmark.py --evaluate runs/v5.9.1-core
```

Les résultats antérieurs ne sont pas utilisés pour répondre au modèle. Les versions sont comparables à condition de sélectionner exactement les mêmes cas, le même modèle/checkpoint/quantification, le même serveur, les mêmes Valves et les mêmes fixtures. Les entrées sont déterministes; l'inférence à température 0,2 ne l'est pas. Même température zéro ne garantit pas le déterminisme du backend. Les logs ne capturent pas automatiquement le checkpoint réel ou la quantification; les documenter séparément côté serveur. Le préflight ne compte pas dans les temps/tokens des scénarios.

## 7. Validation de ce kit

- 112 entrées et 15 DOCX validés structurellement, empreintes contrôlées.
- Python de préparation : 3.13.5; Python 3.12 GPU à tester sur la VM, dépendances compatibles selon leurs plages déclarées. Versions résolues par pip conservées à chaque run.
- Test d'intégration **hors GPU**, avec serveur HTTP factice de développement (non inclus dans la distribution) : AVA-001 et AVA-016 ont publié un DOCX via le vrai point d'entrée, EXTRA-007 et EXTRA-008 ont renvoyé les diagnostics attendus sans publication. Les réponses du stub étaient préparées, donc ce test ne mesure pas les capacités d'un LLM.
- Les checks de transfert ont reproduit les défauts connus sur les sorties historiques : AVA-067 orientation, AVA-083/084 et STRESS-004 sauts de page.
- Le corpus n'a pas encore fait l'objet d'une campagne avec le vrai modèle 160B, ni d'une validation visuelle Word exhaustive. Les documents sont courts mais la grammaire et le contexte AVA peuvent être volumineux.

Pour une évaluation complète incluant l'orchestrateur et les services réels de fichiers OpenWebUI, une campagne séparée sur l'instance réelle reste nécessaire.
