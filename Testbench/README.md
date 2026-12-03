# Testbench du moteur de calcul

Banc de test TypeScript, **miroir du module VBA** [`M_PlanningEquipe`](../Sources/PlanningEquie_UTF8.bas) (fichier à importer : [`Sources/PlanningEquie.bas`](../Sources/PlanningEquie.bas)). Il reproduit les 3 passes de `RecalculerSaisie` et la simulation jour par jour de `PartagerCapacite`, pour valider les règles de calcul **hors Excel**, en ligne de commande.

## Lancer la simulation

Depuis la racine du dépôt :

```bash
# Option 1 : tsx (Node.js 18 ou plus récent, tsx est téléchargé automatiquement)
npx tsx Testbench/testbench.ts

# Option 2 : Node.js natif (version 22.6 ou plus récente)
node --experimental-strip-types Testbench/testbench.ts

# Option 3 : Deno
deno run Testbench/testbench.ts
```

Le banc exécute les 7 scénarios, affiche pour chaque tâche le début calculé, la fin calculée et le retard, et les compare aux **résultats attendus** intégrés dans le fichier (vérifiés à la main).

- code de sortie **0** : tous les scénarios sont conformes ;
- code de sortie **1** : au moins un écart (`EN ECART`), pratique pour une intégration continue.

## Contenu du dossier

- `testbench.ts` : le fichier unique du banc, en 5 sections :
  1. **utilitaires de dates** : un jour = un nombre entier, comme un Double VBA ;
  2. **moteur de simulation** : miroir de `RecalculerSaisie` (passes 1 à 3) ;
  3. **stimuli** : les scénarios d'entrée ;
  4. **résultats attendus** : débuts, fins et retards validés à la main ;
  5. **exécution** : comparaison moteur / attendu, code de sortie.

## Ce que testent les scénarios

| Scénario | Règle validée |
|---|---|
| S1 | 2 tâches explicites en parallèle (50 % chacune) + 1 chaînée : la chaînée démarre **après la fin partagée** (10 jours ouvrés), pas après la fin individuelle (5 jours) |
| S2 | Chaînage après une tâche **terminée** dans le passé : début affiché = lendemain de la fin théorique, mais le travail restant démarre aujourd'hui |
| S3 | Double chaînage ; le début de la 3e tâche saute le week-end |
| S4 | Partage puis retour à 100 % quand la tâche en parallèle se termine ; le début chaîné saute le jour férié (Noël) |
| S5 | Absences (congés) : jours non travaillés, y compris pour le calcul du début chaîné |
| S6 | Avancement 50 % + partage : reste à faire partagé, puis la tâche repasse à 100 % pour finir |
| S7 | Deux tâches terminées, la seconde sans début : chaînage sur la fin théorique de la première |

`aujourdhui` est figé au jeudi 3 décembre 2026 dans tous les scénarios : les résultats attendus sont reproductibles quel que soit le jour de lancement.

## Ajouter un scénario

1. Ajouter une entrée dans `SCENARIOS` (une tâche = une ligne du tableau Saisie : prénom, état, avancement, durée, début saisi ou `null` pour le chaînage) ;
2. Calculer les débuts, fins et retards attendus, les ajouter dans `ATTENDU` avec un commentaire expliquant chaque valeur ;
3. Relancer : le scénario doit afficher `conforme`.

## Correspondance avec le module VBA

| TypeScript (testbench) | VBA (`M_PlanningEquipe`) |
|---|---|
| `jourDispo` | `JourDispo` (lundi-vendredi, hors fériés, hors absences) |
| `prochainJourDispo` | `ProchainJourDispo` |
| `finTache` | `FinTache` |
| `joursOuvresEntre` | `JoursOuvresEntre` |
| `recalculer` (passes 1 à 3) | `RecalculerSaisie` |
| boucle jour par jour du PAS 2 | `PartagerCapacite` |
| `EPS_TRAVAIL` | `EPS_TRAVAIL` |

## Différences assumées avec Excel

- **Jours fériés** : donnés par une liste explicite par scénario ; le module VBA les lit dans la feuille Jours Fériés (calculés par l'algorithme de Pâques via `AjouterFeriesAnnee`).
- **Capacité hebdomadaire** (colonne B de la feuille Équipe) : elle sert uniquement à la grille Charge ; le calcul des fins de tâches ne l'utilise pas, le testbench non plus.
- **État automatique** : le VBA déduit l'état d'une cellule vide d'après l'avancement ; les scénarios donnent l'état explicitement.
- La mise en forme (couleurs, légendes) n'est pas testée : ce n'est pas du calcul.
