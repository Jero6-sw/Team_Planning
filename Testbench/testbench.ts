// ============================================================================
//  TESTBENCH - PLANNING ÉQUIPE
//  Miroir TypeScript du moteur de calcul du module VBA M_PlanningEquipe
//  (Sources/PlanningEquie.bas). Voir Testbench/README.md pour le lancement.
// ----------------------------------------------------------------------------
//  Le banc de test valide hors Excel les règles de calcul du planning :
//    - CHAÎNAGE : une tâche sans date de début (Début vide dans Saisie)
//      démarre le premier jour disponible après la fin CALCULÉE de la tâche
//      précédente de la même personne (ordre du tableau) - fin calculée en
//      tenant compte du partage de capacité, donc décalée si la précédente
//      a été ralentie par des tâches menées en parallèle.
//    - PARTAGE DE CAPACITÉ : 100 % maximum par personne. Quand k tâches
//      d'une même personne sont actives le même jour, chacune avance de
//      1/k journée (2 tâches = 50 % chacune, donc 2 fois plus longtemps).
//    - PROJECTION : reste à faire = durée x (100 - avancement) %, arrondi
//      au jour entier supérieur, démarré au plus tôt aujourd'hui.
//    - RETARD : jours ouvrés (hors week-ends et fériés) entre la fin
//      théorique (début + durée à 100 %) et la fin calculée.
//  Code de sortie : 0 = tous les scénarios passent, 1 = au moins un écart.
// ============================================================================

// ---------------------------------------------------------------------------
// 1. UTILITAIRES DE DATES
//    Un jour = un nombre entier, comme un Double VBA : l'arithmétique de
//    dates se réduit à des +1 et des comparaisons (voir ASTUCE VBA du
//    module). Formes des objets :
//      TacheStim : { prenom, etat ("T"/"EC"/"NC"), avancement (0-100),
//                    duree (jours ouvrés), debut (date ISO ou null =
//                    chaînage automatique) }
//      Scenario   : { nom, description, aujourdhui (ISO), feries (ISO[]),
//                    absences ({prenom, de, a}[]), taches (TacheStim[]) }
//      Resultat   : { prenom, debut, fin, finTh, retard }
// ---------------------------------------------------------------------------
var EPS_TRAVAIL = 0.000001;   // miroir de la constante VBA
var MS_JOUR = 86400000;

// Date ISO (ex. 2026-12-03) vers numéro de jour.
function numeroJour(iso) {
  return Math.round(Date.parse(iso + "T00:00:00Z") / MS_JOUR);
}

// Numéro de jour vers date ISO.
function isoJour(n) {
  return new Date(n * MS_JOUR).toISOString().slice(0, 10);
}

// 0 = dimanche ... 6 = samedi (comme Weekday(d, vbSunday) en VBA).
function jourSemaine(n) {
  return new Date(n * MS_JOUR).getUTCDay();
}

// ---------------------------------------------------------------------------
// 2. MOTEUR : miroir de RecalculerSaisie (les 3 passes du module VBA).
//    Chaque bloc indique la fonction VBA qu'il reflète.
// ---------------------------------------------------------------------------
function recalculer(sc) {
  var auj = numeroJour(sc.aujourdhui);         // joue le rôle de Date en VBA
  var feries = sc.feries.map(numeroJour);       // joue le rôle de EstFerie
  var absences = sc.absences.map(function (a) { // joue le rôle de EstAbsent
    return { prenom: a.prenom, de: numeroJour(a.de), a: numeroJour(a.a) };
  });

  // JourDispo : lundi-vendredi, hors fériés, hors absences de la personne.
  function estWeekend(d) {
    var j = jourSemaine(d);
    return j === 0 || j === 6;
  }
  function estFerie(d) { return feries.indexOf(d) >= 0; }
  function estAbsent(p, d) {
    for (var i = 0; i < absences.length; i = i + 1) {
      var a = absences[i];
      if (a.prenom === p && d >= a.de && d <= a.a) { return true; }
    }
    return false;
  }
  function jourDispo(p, d) {
    return !estWeekend(d) && !estFerie(d) && !estAbsent(p, d);
  }

  // ProchainJourDispo (garde-fou 365 jours comme en VBA).
  function prochainJourDispo(p, d) {
    var x = d, garde = 0;
    while (!jourDispo(p, x) && garde < 365) { x = x + 1; garde = garde + 1; }
    return x;
  }

  // FinTache : duree jours disponibles en comptant le jour de début.
  function finTache(p, debut, duree) {
    var d = prochainJourDispo(p, debut);
    var n = 0;
    if (duree <= 0) { return d; }
    while (n < duree) {
      if (jourDispo(p, d)) { n = n + 1; }
      if (n < duree) { d = d + 1; }
    }
    return d;
  }

  // JoursOuvresEntre : hors week-ends et fériés, absences ignorées.
  function joursOuvresEntre(d1, d2) {
    if (d2 < d1) { return 0; }
    var n = 0;
    for (var d = d1; d <= d2; d = d + 1) {
      if (!estWeekend(d) && !estFerie(d)) { n = n + 1; }
    }
    return n;
  }

  var n = sc.taches.length;
  var tPrenom = [], tEtat = [], tAv = [], tDuree = [], tDeb = [];
  var tChaine = [], tSimul = [], tReste = [], tDemarr = [], tFin = [], tFinTh = [];

  // ---- PAS 1 : débuts, restes à faire et projections individuelles
  // (à 100 % chacune, comme si la tâche était seule)
  var finsPrec = {};   // fin projetée par personne (clé = prénom)
  for (var r = 0; r < n; r = r + 1) {
    var st = sc.taches[r];
    var prenom = st.prenom.trim();
    tPrenom[r] = prenom;
    tEtat[r] = st.etat;
    tAv[r] = Math.min(100, Math.max(0, st.avancement));
    tDuree[r] = Math.max(0, st.duree);

    var deb;
    if (st.debut !== null && st.debut !== undefined) {
      deb = numeroJour(st.debut);   // Début saisi
      tChaine[r] = false;
    } else {
      tChaine[r] = true;            // Début vide : chaînage automatique
      if (st.etat === "T" || tDuree[r] <= 0) {
        // Tâche terminée (ou durée nulle) : chaînage sur la fin projetée
        // de la précédente (rien à simuler)
        var fp = finsPrec[prenom];
        deb = prochainJourDispo(prenom, fp !== undefined ? fp + 1 : auj);
      } else {
        deb = 0;                    // fixé par le PAS 2, une fois la fin
      }                             // réelle de la précédente connue
    }
    tDeb[r] = deb;

    // Fin théorique = planning d'origine : début + durée à 100 %
    if (tChaine[r] && deb === 0) {
      tFinTh[r] = finTache(prenom, prochainJourDispo(prenom, auj), tDuree[r]);
    } else {
      tFinTh[r] = finTache(prenom, deb, tDuree[r]);
    }

    if (st.etat === "T" || tDuree[r] <= 0) {
      tFin[r] = tFinTh[r];
      tReste[r] = 0;
      tSimul[r] = false;
    } else {
      // Reste à faire (miroir de WorksheetFunction.RoundUp)
      var reste;
      if (tAv[r] <= 0) {
        reste = tDuree[r];
      } else {
        reste = Math.ceil(tDuree[r] * (100 - tAv[r]) / 100 - 1e-9);
        if (reste < 1) { reste = 1; }
      }
      // Le reste à faire démarre au plus tôt aujourd'hui
      var demarr = deb > auj ? deb : auj;
      tReste[r] = reste;
      tDemarr[r] = demarr;
      tSimul[r] = true;
      // Projection individuelle (secours si la simulation déraille)
      tFin[r] = finTache(prenom, demarr, reste);
    }
    finsPrec[prenom] = tFin[r];
  }

  // ---- PAS 2 : partage de capacité et chaînage ----
  // (miroir de PartagerCapacite, simulation jour par jour par personne)
  var dejaVues = {};
  for (var i = 0; i < n; i = i + 1) {
    var p = tPrenom[i];
    if (p === "" || dejaVues[p]) { continue; }
    dejaVues[p] = true;

    // Rassembler TOUTES les tâches de la personne, ordre du tableau
    // (les terminées servent de point de départ au chaînage)
    var idx = [];
    for (var j0 = 0; j0 < n; j0 = j0 + 1) {
      if (tPrenom[j0] === p) { idx.push(j0); }
    }
    var nbT = idx.length;
    if (nbT === 0) { continue; }

    var restes = [];
    var demarrS = [];   // 0 = pas encore démarrée
    var total = 0;
    for (var k0 = 0; k0 < nbT; k0 = k0 + 1) {
      restes.push(0);
      demarrS.push(0);
      if (tSimul[idx[k0]]) {
        restes[k0] = tReste[idx[k0]];
        total = total + tReste[idx[k0]];
        if (!tChaine[idx[k0]]) {
          demarrS[k0] = tDemarr[idx[k0]];            // début saisi
        } else if (k0 === 0) {
          // première tâche de la personne sans début : au plus tôt aujourd'hui
          demarrS[k0] = prochainJourDispo(p, auj);
          tDeb[idx[k0]] = demarrS[k0];
        } else if (!tSimul[idx[k0 - 1]]) {
          // la précédente est terminée, sa fin est connue : juste après
          demarrS[k0] = prochainJourDispo(p, tFin[idx[k0 - 1]] + 1);
          tDeb[idx[k0]] = demarrS[k0];
        }
        // sinon : début fixé le jour où la précédente se terminera
      }
    }

    // Simulation jour par jour, à partir d'aujourd'hui
    var d = auj;
    var garde = 0;
    var fini = false;
    while (!fini && garde <= total * 3 + 1100) {
      // Tâches actives ce jour (démarrées, reste à faire)
      var k = 0;
      for (var j1 = 0; j1 < nbT; j1 = j1 + 1) {
        if (restes[j1] > EPS_TRAVAIL && demarrS[j1] > 0 && demarrS[j1] <= d) { k = k + 1; }
      }
      if (k > 0 && jourDispo(p, d)) {
        // Chaque tâche active consomme 1/k journée
        for (var j2 = 0; j2 < nbT; j2 = j2 + 1) {
          if (restes[j2] > EPS_TRAVAIL && demarrS[j2] > 0 && demarrS[j2] <= d) {
            restes[j2] = restes[j2] - 1 / k;
            if (restes[j2] <= EPS_TRAVAIL) {
              restes[j2] = 0;
              tFin[idx[j2]] = d;   // fin le jour du dernier travail
              // CHAÎNAGE : la suivante sans début démarre le premier jour
              // disponible après cette fin calculée (partage compris)
              if (j2 + 1 < nbT && tSimul[idx[j2 + 1]]
                  && tChaine[idx[j2 + 1]] && demarrS[j2 + 1] === 0) {
                demarrS[j2 + 1] = prochainJourDispo(p, d + 1);
                tDeb[idx[j2 + 1]] = demarrS[j2 + 1];
              }
            }
          }
        }
      }
      fini = true;
      for (var j3 = 0; j3 < nbT; j3 = j3 + 1) {
        if (restes[j3] > EPS_TRAVAIL) { fini = false; }
      }
      d = d + 1;
      garde = garde + 1;
    }
    // Sécurité : chaînée jamais démarrée (garde-fou) = repart d'aujourd'hui
    for (var j4 = 0; j4 < nbT; j4 = j4 + 1) {
      if (tSimul[idx[j4]] && tChaine[idx[j4]] && tDeb[idx[j4]] === 0) {
        tDeb[idx[j4]] = prochainJourDispo(p, auj);
      }
    }
  }

  // ---- PAS 3 : écriture, fin théorique des chaînées, retard ----
  var res = [];
  for (var r2 = 0; r2 < n; r2 = r2 + 1) {
    if (tChaine[r2] && tDeb[r2] > 0) {
      tFinTh[r2] = finTache(tPrenom[r2], tDeb[r2], tDuree[r2]);
    }
    var retard = tFin[r2] > tFinTh[r2] ? joursOuvresEntre(tFinTh[r2] + 1, tFin[r2]) : 0;
    res.push({
      prenom: tPrenom[r2],
      debut: isoJour(tDeb[r2]),     // colonne Début calculé
      fin: isoJour(tFin[r2]),       // colonne Fin calculée
      finTh: isoJour(tFinTh[r2]),   // fin théorique (indicative)
      retard: retard                // colonne Retard
    });
  }
  return res;
}

// ---------------------------------------------------------------------------
// 3. STIMULI : les scénarios de test.
//    "aujourdhui" est figé au jeudi 3 décembre 2026 pour que les résultats
//    attendus soient reproductibles quel que soit le jour de lancement.
//    Une tâche = une ligne du tableau Saisie ; debut null = chaînage.
// ---------------------------------------------------------------------------
var SCENARIOS = [
  {
    nom: "S1",
    description: "2 taches explicites en parallele + 1 chainee : la chainee doit demarrer APRES la fin partagee (10 j a 50 %), pas apres la fin individuelle (5 j)",
    aujourdhui: "2026-12-03",
    feries: [],
    absences: [],
    taches: [
      { prenom: "Alex", etat: "NC", avancement: 0, duree: 5, debut: "2026-12-03" },
      { prenom: "Alex", etat: "NC", avancement: 0, duree: 5, debut: "2026-12-03" },
      { prenom: "Alex", etat: "NC", avancement: 0, duree: 5, debut: null }
    ]
  },
  {
    nom: "S2",
    description: "Chaine apres une tache TERMINEE dans le passe : debut affiche = lendemain de la fin theorique, travail restant demarre aujourd'hui",
    aujourdhui: "2026-12-03",
    feries: [],
    absences: [],
    taches: [
      { prenom: "Bea", etat: "T", avancement: 100, duree: 3, debut: "2026-11-20" },
      { prenom: "Bea", etat: "NC", avancement: 0, duree: 3, debut: null }
    ]
  },
  {
    nom: "S3",
    description: "Double chainage : T2 demarre apres T1, T3 apres T2 ; le debut de T3 saute le week-end (samedi 12)",
    aujourdhui: "2026-12-03",
    feries: [],
    absences: [],
    taches: [
      { prenom: "Chloe", etat: "NC", avancement: 0, duree: 4, debut: "2026-12-03" },
      { prenom: "Chloe", etat: "NC", avancement: 0, duree: 3, debut: null },
      { prenom: "Chloe", etat: "NC", avancement: 0, duree: 2, debut: null }
    ]
  },
  {
    nom: "S4",
    description: "Partage puis retour a 100 % : T3 (4 j) rejoint T1 (10 j) en route et finit avant elle ; T2 chainee apres T1 saute le ferie de Noel",
    aujourdhui: "2026-12-03",
    feries: ["2026-12-25"],
    absences: [],
    taches: [
      { prenom: "David", etat: "NC", avancement: 0, duree: 10, debut: "2026-12-03" },
      { prenom: "David", etat: "NC", avancement: 0, duree: 5, debut: null },
      { prenom: "David", etat: "NC", avancement: 0, duree: 4, debut: "2026-12-10" }
    ]
  },
  {
    nom: "S5",
    description: "Absences (conges) : les jours d'absence ne sont pas travailles, ni par la tache en cours ni par le chainage du debut suivant",
    aujourdhui: "2026-12-03",
    feries: [],
    absences: [{ prenom: "Emma", de: "2026-12-08", a: "2026-12-09" }],
    taches: [
      { prenom: "Emma", etat: "NC", avancement: 0, duree: 4, debut: "2026-12-03" },
      { prenom: "Emma", etat: "NC", avancement: 0, duree: 2, debut: null }
    ]
  },
  {
    nom: "S6",
    description: "Avancement 50 % + partage : reste a faire 5 j partage avec T2 (4 j) ; quand T2 se termine, T1 repasse a 100 % pour finir",
    aujourdhui: "2026-12-03",
    feries: [],
    absences: [],
    taches: [
      { prenom: "Farid", etat: "EC", avancement: 50, duree: 10, debut: "2026-11-30" },
      { prenom: "Farid", etat: "NC", avancement: 0, duree: 4, debut: "2026-12-03" }
    ]
  },
  {
    nom: "S7",
    description: "Deux taches TERMINEES, la seconde sans debut : chainage sur la fin theorique de la premiere (cas gere hors simulation)",
    aujourdhui: "2026-12-03",
    feries: [],
    absences: [],
    taches: [
      { prenom: "Gabriel", etat: "T", avancement: 100, duree: 2, debut: "2026-11-20" },
      { prenom: "Gabriel", etat: "T", avancement: 100, duree: 2, debut: null }
    ]
  }
];

// ---------------------------------------------------------------------------
// 4. RÉSULTATS ATTENDUS
//    Debut calcule, fin calculee et retard attendus pour chaque tâche,
//    dans l'ordre du tableau. Valeurs vérifiées à la main (voir README).
// ---------------------------------------------------------------------------
var ATTENDU = {
  S1: [
    { debut: "2026-12-03", fin: "2026-12-16", retard: 5 },  // 10 j a 50 %
    { debut: "2026-12-03", fin: "2026-12-16", retard: 5 },  // 10 j a 50 %
    { debut: "2026-12-17", fin: "2026-12-23", retard: 0 }   // apres la fin partagee
  ],
  S2: [
    { debut: "2026-11-20", fin: "2026-11-24", retard: 0 },  // terminee
    { debut: "2026-11-25", fin: "2026-12-07", retard: 6 }   // travail depuis aujourd'hui
  ],
  S3: [
    { debut: "2026-12-03", fin: "2026-12-08", retard: 0 },
    { debut: "2026-12-09", fin: "2026-12-11", retard: 0 },
    { debut: "2026-12-14", fin: "2026-12-15", retard: 0 }   // saute le week-end
  ],
  S4: [
    { debut: "2026-12-03", fin: "2026-12-22", retard: 4 },  // 5 j seule puis partagee
    { debut: "2026-12-23", fin: "2026-12-30", retard: 0 },  // saute Noel
    { debut: "2026-12-10", fin: "2026-12-21", retard: 4 }   // partage avec T1
  ],
  S5: [
    { debut: "2026-12-03", fin: "2026-12-10", retard: 0 },  // conges les 8-9
    { debut: "2026-12-11", fin: "2026-12-14", retard: 0 }
  ],
  S6: [
    { debut: "2026-11-30", fin: "2026-12-15", retard: 2 },  // reste 5 j puis 100 %
    { debut: "2026-12-03", fin: "2026-12-14", retard: 4 }
  ],
  S7: [
    { debut: "2026-11-20", fin: "2026-11-23", retard: 0 },
    { debut: "2026-11-24", fin: "2026-11-25", retard: 0 }    // chainee sur la fin de T1
  ]
};

// ---------------------------------------------------------------------------
// 5. EXÉCUTION : compare le moteur aux résultats attendus.
//    Renvoie true si tous les scénarios sont conformes.
// ---------------------------------------------------------------------------
function principal() {
  var echecs = 0;
  console.log("Testbench Planning equipe : miroir TypeScript du moteur VBA");
  console.log("==============================================================");
  console.log("");
  for (var i = 0; i < SCENARIOS.length; i = i + 1) {
    var sc = SCENARIOS[i];
    var attends = ATTENDU[sc.nom];
    var res = recalculer(sc);
    var scenarioOk = true;
    console.log(sc.nom + " : " + sc.description);
    for (var r = 0; r < res.length; r = r + 1) {
      var a = attends[r];
      var ok = res[r].debut === a.debut && res[r].fin === a.fin && res[r].retard === a.retard;
      if (!ok) { scenarioOk = false; echecs = echecs + 1; }
      var ligne = "  " + (ok ? "OK   " : "ECHEC") + " " + res[r].prenom;
      ligne = ligne + " : debut " + res[r].debut;
      if (res[r].debut !== a.debut) { ligne = ligne + " (attendu " + a.debut + ")"; }
      ligne = ligne + ", fin " + res[r].fin;
      if (res[r].fin !== a.fin) { ligne = ligne + " (attendu " + a.fin + ")"; }
      ligne = ligne + ", retard " + res[r].retard;
      if (res[r].retard !== a.retard) { ligne = ligne + " (attendu " + a.retard + ")"; }
      ligne = ligne + "  [fin theorique " + res[r].finTh + "]";
      console.log(ligne);
    }
    console.log("  => " + (scenarioOk ? "conforme" : "EN ECART"));
    console.log("");
  }
  if (echecs === 0) {
    console.log(SCENARIOS.length + "/" + SCENARIOS.length + " scenarios conformes : BANC DE TEST REUSSI");
  } else {
    console.log((SCENARIOS.length - echecs) + "/" + SCENARIOS.length + " scenarios conformes : " + echecs + " EN ECHEC");
  }
  return echecs === 0;
}

var BANC_OK = principal();
if (!BANC_OK && typeof process !== "undefined" && typeof process.exit === "function") {
  process.exit(1);
}
