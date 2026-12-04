# Testbench du moteur de calcul

Banc de test TypeScript, **miroir du module VBA** [`M_PlanningEquipe`](../Sources/PlanningEquipe_UTF8.bas) (fichier à importer : [`Sources/PlanningEquipe.bas`](../Sources/PlanningEquipe.bas)). Il reproduit les 3 passes de `RecalculerSaisie`, la simulation jour par jour de `PartagerCapacite`, et la couche charge du Résumé (`ChargeSemaine`, `JoursAbsence`), pour valider les règles de calcul **hors Excel**, en ligne de commande.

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

Le banc exécute les 12 scénarios, affiche pour chaque tâche le début calculé, la fin calculée et le retard, les compare aux **résultats attendus** intégrés dans le fichier (vérifiés à la main), puis valide la couche charge (S8), les types d'absence (S9), le diagnostic des prénoms inconnus (S10), l'équivalence pleine plage / somme par semaine (S11) et l'exclusion des membres avec l'abréviation des projets (S12).

- code de sortie **0** : tous les scénarios sont conformes ;
- code de sortie **1** : au moins un écart (`EN ECART`), pratique pour une intégration continue.

## Contenu du dossier

- `testbench.ts` : le fichier unique du banc, en 5 sections :
  1. **utilitaires de dates** : un jour = un nombre entier, comme un Double VBA ;
  2. **calendrier + moteur de simulation** : miroir de `EstFerie`/`EstAbsent`/`JourDispo` et de `RecalculerSaisie` (passes 1 à 3) ;
  3. **couche charge** : miroir de `ChargeSemaine`, `JoursAbsence`, `NormaliserType`/`EstTypeAbsence` et du Résumé PAR PERSONNE (horizon automatique inclus) ;
  4. **stimuli** : les scénarios d'entrée ;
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
| S8 | **Résumé PAR PERSONNE** sur les données d'exemple de `ConstruireClasseur` : charges exactes sur la fenêtre des 3 prochains mois (14 / 5 / 10 / 0 j), taux entre 0 et 100 %, charge jamais supérieure à la disponibilité (100 % max par personne) |
| S9 | **Types d'absence tolérants** : "Congés", "congé payé" et "Formation" reconnus quelle que soit la casse ou les accents ; `EstAbsent` ignore le type (tout type d'absence rend le jour indisponible) |
| S10 | **Prénoms inconnus de l'équipe** : des tâches planifiées dans l'horizon pour des prénoms absents de la feuille Équipe donnent des charges PAR PERSONNE nulles ; le diagnostic du Résumé doit nommer ces prénoms (cause la plus fréquente de « charges à 0 ») |
| S11 | **Équivalence pleine plage / somme par semaine** : pour chaque membre, la charge d'une plage (plein horizon de la grille, fenêtre des X prochains mois du PAR PERSONNE) est égale à la somme des charges des semaines qui la couvrent (`ChargesParSemaine`) ; invariant : aucune tâche n'a une fin calculée antérieure à son début effectif |
| S12 | **Exclusion et abréviation** : un membre marqué « exclu » (champ `exclu`, miroir du mot-clé en colonne C de la feuille Équipe) disparaît des statistiques de charge ; l'abréviation d'un projet (miroir de `TrigrammeProjet`) prend les 3 premiers caractères de chacun de ses deux premiers mots (espaces et tirets = séparateurs) |

`aujourdhui` est figé au jeudi 3 décembre 2026 dans tous les scénarios : les résultats attendus sont reproductibles quel que soit le jour de lancement.

## Ajouter un scénario

1. Ajouter une entrée dans `SCENARIOS` (une tâche = une ligne du tableau Saisie : prénom, état, avancement, durée, début saisi ou `null` pour le chaînage) ;
2. Calculer les débuts, fins et retards attendus, les ajouter dans `ATTENDU` avec un commentaire expliquant chaque valeur ;
3. Relancer : le scénario doit afficher `conforme`.

## Correspondance avec le module VBA

| TypeScript (testbench) | VBA (`M_PlanningEquipe`) |
|---|---|
| `calendrier` (fabrique) | `EstFerie` + `EstAbsent` + `JourDispo` + `ProchainJourDispo` + `FinTache` + `JoursOuvresEntre` |
| `jourDispo` | `JourDispo` (lundi-vendredi, hors fériés, hors absences) |
| `prochainJourDispo` | `ProchainJourDispo` |
| `finTache` | `FinTache` |
| `joursOuvresEntre` | `JoursOuvresEntre` |
| `recalculer` (passes 1 à 3) | `RecalculerSaisie` |
| boucle jour par jour du PAS 2 | `PartagerCapacite` |
| `chargeSemaine` | `ChargeSemaine` (un jour couvert compte une seule fois, filtre projet optionnel géré par `IsMissing` : sans filtre, tous les projets comptent) |
| `joursAbsence` | `JoursAbsence` (jours du type demandé, hors week-ends et fériés) |
| `normaliserType` / `estTypeAbsence` | `NormaliserType` / `EstTypeAbsence` (type reconnu sans casse ni accents) |
| `resumerEquipe` | bloc PAR PERSONNE de `MajResume` + `Horizon` / `AutoDebutGrille` (M2 vide = lundi de la semaine en cours) |
| `chargesParSemaine` | `ChargesParSemaine` (charges par semaine en une passe pleine plage) |
| `trigrammeProjet` | `TrigrammeProjet` (abréviation du nom de projet pour la grille) |
| `ajouterMois` | `DateAdd("m", ...)` (fenêtre des X prochains mois du PAR PERSONNE) |
| `diagnostiquer` | scan de diagnostic de `MajResume` (charges nulles : dates, horizon, prénoms inconnus, disponibilité) |
| `EPS_TRAVAIL` | `EPS_TRAVAIL` |

## Différences assumées avec Excel

- **Jours fériés** : donnés par une liste explicite par scénario ; le module VBA les lit dans la feuille Jours Fériés (calculés par l'algorithme de Pâques via `AjouterFeriesAnnee`).
- **Capacité hebdomadaire** (colonne B de la feuille Équipe) : le calcul des fins de tâches ne l'utilise pas ; seuls les scénarios à membres (S8) s'en servent, comme le Résumé et la grille Charge, pour plafonner la disponibilité.
- **État automatique** : le VBA déduit l'état d'une cellule vide d'après l'avancement ; les scénarios donnent l'état explicitement.
- **Numérotation, mise en forme (couleurs, légendes, diagnostic)** : pas testés, ce n'est pas du calcul.
