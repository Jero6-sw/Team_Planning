// ============================================================================
//  TESTBENCH - PLANNING ÉQUIPE
//  Miroir TypeScript du module VBA M_PlanningEquipe
//  (Sources/PlanningEquipe.bas). Voir Testbench/README.md pour le lancement.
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
//    - CHARGE (S8) : un jour disponible couvert par au moins une tâche
//      compte UNE fois (100 % max par personne). Le Résumé PAR PERSONNE
//      additionne les charges des semaines de l'horizon : elles doivent
//      être non nulles dès qu'une tâche couvre des jours disponibles.
//    - ABSENCES (S9) : le type d'absence ("Congé", "Formation") est
//      reconnu sans tenir compte de la casse ni des accents ("Congés",
//      "congé payé"...) - miroir de NormaliserType / EstTypeAbsence.
//    - DIAGNOSTIC (S10) : des tâches planifiées dans l'horizon pour des
//      prénoms absents de la feuille Équipe donnent des charges PAR
//      PERSONNE nulles ; le diagnostic du Résumé doit les nommer.
//    - ÉQUIVALENCE (S11) : la charge d'une plage est égale à la somme
//      des charges des semaines qui la couvrent (pleine plage de la
//      grille Charge et PAR SEMAINE, fenêtre des X prochains mois du
//      PAR PERSONNE) ; aucune tâche n'a une fin calculée antérieure
//      à son début effectif.
//    - FENÊTRE & EXCLUSION (S12) : le taux PAR PERSONNE porte sur les
//      X prochains mois (M7 de la feuille Équipe) ; un membre marqué
//      « exclu » (colonne C) disparaît des statistiques de charge ;
//      l'abréviation d'un projet = 3 premiers caractères de chacun
//      de ses deux premiers mots (miroir de TrigrammeProjet).
//  Code de sortie : 0 = tous les scénarios passent, 1 = au moins un écart.
// ============================================================================

// ---------------------------------------------------------------------------
// 1. UTILITAIRES DE DATES
//    Un jour = un nombre entier, comme un Double VBA : l'arithmétique de
//    dates se réduit à des +1 et des comparaisons (voir ASTUCE VBA du
//    module). Formes des objets :
//      TacheStim : { prenom, etat ("T"/"EC"/"NC"), avancement (0-100),
//                    duree (jours ouvrés), debut (date ISO ou null =
//                    chaînage automatique), projet (nom, optionnel) }
//      Scenario   : { nom, description, aujourdhui (ISO), feries (ISO[]),
//                    absences ({prenom, de, a, type}[]), taches (TacheStim[]),
//                    membres ({prenom, capacite, exclu ?}[], optionnel),
//                    nbSemaines (optionnel, défaut 26 : M3),
//                    moisTaux (optionnel, défaut 3 : M7 de Équipe) }
//      Resultat   : { prenom, projet, debut, fin, finTh, retard }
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

// Ajoute des mois calendaires à un numéro de jour (miroir de
// DateAdd("m", ...) : le 31 janvier + 1 mois donne le 28/29 février).
function ajouterMois(n, mois) {
  var d = new Date(n * MS_JOUR);
  var cible = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + mois, 1));
  var dernier = new Date(Date.UTC(cible.getUTCFullYear(), cible.getUTCMonth() + 1, 0)).getUTCDate();
  var jour = Math.min(d.getUTCDate(), dernier);
  return Math.round(Date.UTC(cible.getUTCFullYear(), cible.getUTCMonth(), jour) / MS_JOUR);
}

// ---------------------------------------------------------------------------
// 2. CALENDRIER : jours disponibles, fériés, absences.
//    Fabrique les fonctions de calendrier d'un scénario (miroir des
//    fonctions EstFerie / EstAbsent / JourDispo / ProchainJourDispo /
//    FinTache / JoursOuvresEntre). Le type d'une absence est porté par
//    l'entrée "type" mais ignoré par estAbsent, comme en VBA (EstAbsent
//    ne regarde pas le type : tout type d'absence rend le jour indisponible).
// ---------------------------------------------------------------------------
function calendrier(sc) {
  var feries = sc.feries.map(numeroJour);       // joue le rôle de EstFerie
  var absences = sc.absences.map(function (a) { // joue le rôle de EstAbsent
    return { prenom: a.prenom, de: numeroJour(a.de), a: numeroJour(a.a), type: a.type || "" };
  });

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

  return {
    feries: feries, absences: absences,
    estWeekend: estWeekend, estFerie: estFerie, estAbsent: estAbsent,
    jourDispo: jourDispo, prochainJourDispo: prochainJourDispo,
    finTache: finTache, joursOuvresEntre: joursOuvresEntre
  };
}

// ---------------------------------------------------------------------------
// 2bis. COUCHE CHARGE : miroir de ChargeSemaine / JoursAbsence /
//    NormaliserType / EstTypeAbsence, et du Résumé PAR PERSONNE
//    (Horizon + AutoDebutGrille : début = lundi de la semaine en
//    cours ; 26 semaines par défaut).
// ---------------------------------------------------------------------------
function normaliserType(t) {
  // Miroir de NormaliserType : minuscules, sans accents.
  var accents = { "é": "e", "è": "e", "ê": "e", "ë": "e",
                  "à": "a", "â": "a", "î": "i", "ï": "i", "ô": "o",
                  "ù": "u", "û": "u", "ü": "u", "ç": "c" };
  return String(t).trim().toLowerCase().split("").map(function (c) {
    return accents[c] || c;
  }).join("");
}

function estTypeAbsence(txt, typ) {
  // Miroir de EstTypeAbsence : "Congés", "congé payé" ou "CONGÉ"
  // correspondent tous à "Congé" (préfixe, sans casse ni accents).
  var s1 = normaliserType(txt);
  var s2 = normaliserType(typ);
  return s1.length > 0 && s2.length > 0 && s1.slice(0, s2.length) === s2;
}

function joursAbsence(cal, prenom, d1, d2, typ) {
  // Miroir de JoursAbsence : jours du type demandé entre d1 et d2,
  // hors week-ends et fériés.
  var n = 0;
  for (var i = 0; i < cal.absences.length; i = i + 1) {
    var a = cal.absences[i];
    if (a.prenom === prenom && estTypeAbsence(a.type, typ) && a.de <= d2 && a.a >= d1) {
      var de = Math.max(a.de, d1);
      var a_ = Math.min(a.a, d2);
      for (var d = de; d <= a_; d = d + 1) {
        if (!cal.estWeekend(d) && !cal.estFerie(d)) { n = n + 1; }
      }
    }
  }
  return n;
}

function trigrammeProjet(nom) {
  // Miroir de TrigrammeProjet : les 3 premiers caractères du 1er mot,
  // un espace, puis les 3 premiers caractères du 2e mot du nom du
  // projet (« Projet Alpha » -> « Pro Alp »). Espaces et tirets sont
  // des séparateurs ; un 3e mot ou plus est ignoré.
  var brut = String(nom === null || nom === undefined ? "" : nom).trim().split("-").join(" ").split(" ");
  var res = "";
  var n = 0;
  for (var i = 0; i < brut.length; i = i + 1) {
    if (brut[i].length > 0) {
      n = n + 1;
      if (n === 1) { res = brut[i].slice(0, 3); }
      else if (n === 2) { res = res + " " + brut[i].slice(0, 3); break; }
    }
  }
  return res;
}

function chargeSemaine(cal, res, prenom, d1, d2, projetFiltre) {
  // Miroir de ChargeSemaine : chaque jour disponible de [d1;d2] couvert
  // par AU MOINS une tâche de la personne compte une seule fois (le
  // partage de capacité 100 % max fait qu'un jour ne peut être couvert
  // qu'une fois). Filtre projet optionnel (comparaison sans casse).
  var n = 0;
  for (var d = d1; d <= d2; d = d + 1) {
    if (cal.jourDispo(prenom, d)) {
      for (var i = 0; i < res.length; i = i + 1) {
        var t = res[i];
        if (t.prenom === prenom &&
            (projetFiltre === undefined || projetFiltre === null ||
             (t.projet || "").trim().toLowerCase() === String(projetFiltre).trim().toLowerCase()) &&
            numeroJour(t.debut) <= d && d <= numeroJour(t.fin)) {
          n = n + 1;
          break;
        }
      }
    }
  }
  return n;
}

function chargesParSemaine(cal, res, prenom, debLundi, nbSem) {
  // Miroir de ChargesParSemaine : charge de la personne pour chaque
  // semaine de l'horizon (indices 0 a nbSem-1), en une seule passe
  // jour par jour sur la plage complete. Chaque jour disponible
  // couvert par au moins une tache credite sa semaine. Equivalent a
  // nbSem appels a chargeSemaine (un par semaine) : la propriete est
  // validee par S11.
  var charges = [];
  for (var w = 0; w < nbSem; w = w + 1) { charges.push(0); }
  for (var d = debLundi; d <= debLundi + 7 * nbSem - 1; d = d + 1) {
    if (cal.jourDispo(prenom, d)) {
      for (var i = 0; i < res.length; i = i + 1) {
        var t = res[i];
        if (t.prenom === prenom &&
            numeroJour(t.debut) <= d && d <= numeroJour(t.fin)) {
          var sem = Math.floor((d - debLundi) / 7);
          charges[sem] = charges[sem] + 1;
          break;
        }
      }
    }
  }
  return charges;
}

function resumerEquipe(sc) {
  // Miroir du bloc PAR PERSONNE du Résumé : horizon automatique (M2
  // vide = lundi de la semaine en cours), charge pleine plage et
  // disponibilité cumulée sur les semaines.
  var res = recalculer(sc);
  var cal = calendrier(sc);
  var auj = numeroJour(sc.aujourdhui);
  // M2 vide : début auto = lundi de la SEMAINE EN COURS (miroir de
  // AutoDebutGrille) ; les tâches antérieures ne comptent plus.
  var debLundi = auj - ((jourSemaine(auj) + 6) % 7);   // retour au lundi
  var nbSem = sc.nbSemaines || 26;                   // M3 par défaut
  var moisTaux = sc.moisTaux || 3;
  var finTaux = ajouterMois(debLundi, moisTaux) - 1;
  var membres = sc.membres || [];
  var personnes = [];
  for (var m = 0; m < membres.length; m = m + 1) {
    // Membre exclu (miroir de MembreExclu : mot-clé « exclu » en
    // colonne C de la feuille Équipe) : aucune statistique de charge
    if (membres[m].exclu) { continue; }
    var p = membres[m].prenom;
    var cap = membres[m].capacite || 5;
    var ch = 0;
    var dp = 0;
    // Charge sur la FENÊTRE des X prochains mois (miroir du PAR
    // PERSONNE du Résumé : de debLundi à finTaux)
    ch = chargeSemaine(cal, res, p, debLundi, finTaux);
    for (var w = 0; w < nbSem; w = w + 1) {
      var lundi = debLundi + 7 * w;
      if (lundi > finTaux) { break; }
      var dj = 0;
      var dernierJ = Math.min(lundi + 4, finTaux);
      for (var d = lundi; d <= dernierJ; d = d + 1) {
        if (cal.jourDispo(p, d)) { dj = dj + 1; }
      }
      dp = dp + Math.min(dj, cap);
    }
    personnes.push({ prenom: p, charge: ch, dispo: dp, taux: dp > 0 ? ch / dp : 0 });
  }
  return { debLundi: debLundi, nbSem: nbSem, finTaux: finTaux, personnes: personnes };
}

function diagnostiquer(sc) {
  // Miroir du scan de diagnostic de MajResume (charges nulles) :
  // renvoie la branche choisie + les détails pour vérification.
  var res = recalculer(sc);
  var som = resumerEquipe(sc);
  var membres = sc.membres || [];
  var nbSem = sc.nbSemaines || 26;
  var finTaux = som.finTaux;   // fenêtre des X prochains mois du PAR PERSONNE
  var nAvecDates = 0;
  var nTachesHorizon = 0;
  var inconnus = [];
  for (var i = 0; i < res.length; i = i + 1) {
    nAvecDates = nAvecDates + 1;   // toutes les tâches du stimulus ont des dates
    var deb = numeroJour(res[i].debut);
    var fin = numeroJour(res[i].fin);
    if (deb <= finTaux && fin >= som.debLundi) {
      nTachesHorizon = nTachesHorizon + 1;
      var connu = false;
      for (var m = 0; m < membres.length; m = m + 1) {
        if (membres[m].prenom.toLowerCase() === res[i].prenom.toLowerCase()) { connu = true; }
      }
      if (!connu && inconnus.indexOf(res[i].prenom) < 0) { inconnus.push(res[i].prenom); }
    }
  }
  var sommeCh = 0;
  var sommeDp = 0;
  for (var p = 0; p < som.personnes.length; p = p + 1) {
    sommeCh = sommeCh + som.personnes[p].charge;
    sommeDp = sommeDp + som.personnes[p].dispo;
  }
  var branche = "ok";
  if (nAvecDates === 0) { branche = "dates"; }
  else if (nTachesHorizon === 0) { branche = "horizon"; }
  else if (inconnus.length > 0) { branche = "inconnus"; }
  else if (sommeDp <= 0) { branche = "dispo"; }
  else if (sommeCh <= 0) { branche = "generique"; }
  return { branche: branche, inconnus: inconnus, personnes: som.personnes };
}

// ---------------------------------------------------------------------------
// 3. MOTEUR : miroir de RecalculerSaisie (les 3 passes du module VBA).
//    Chaque bloc indique la fonction VBA qu'il reflète.
// ---------------------------------------------------------------------------
function recalculer(sc) {
  var cal = calendrier(sc);
  var auj = numeroJour(sc.aujourdhui);         // joue le rôle de Date en VBA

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
        deb = cal.prochainJourDispo(prenom, fp !== undefined ? fp + 1 : auj);
      } else {
        deb = 0;                    // fixé par le PAS 2, une fois la fin
      }                             // réelle de la précédente connue
    }
    tDeb[r] = deb;

    // Fin théorique = planning d'origine : début + durée à 100 %
    if (tChaine[r] && deb === 0) {
      tFinTh[r] = cal.finTache(prenom, cal.prochainJourDispo(prenom, auj), tDuree[r]);
    } else {
      tFinTh[r] = cal.finTache(prenom, deb, tDuree[r]);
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
      tFin[r] = cal.finTache(prenom, demarr, reste);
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
          demarrS[k0] = cal.prochainJourDispo(p, auj);
          tDeb[idx[k0]] = demarrS[k0];
        } else if (!tSimul[idx[k0 - 1]]) {
          // la précédente est terminée, sa fin est connue : juste après
          demarrS[k0] = cal.prochainJourDispo(p, tFin[idx[k0 - 1]] + 1);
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
      if (k > 0 && cal.jourDispo(p, d)) {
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
                demarrS[j2 + 1] = cal.prochainJourDispo(p, d + 1);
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
        tDeb[idx[j4]] = cal.prochainJourDispo(p, auj);
      }
    }
  }

  // ---- PAS 3 : écriture, fin théorique des chaînées, retard ----
  var res = [];
  for (var r2 = 0; r2 < n; r2 = r2 + 1) {
    if (tChaine[r2] && tDeb[r2] > 0) {
      tFinTh[r2] = cal.finTache(tPrenom[r2], tDeb[r2], tDuree[r2]);
    }
    var retard = tFin[r2] > tFinTh[r2] ? cal.joursOuvresEntre(tFinTh[r2] + 1, tFin[r2]) : 0;
    res.push({
      prenom: tPrenom[r2],
      projet: (sc.taches[r2].projet || "").trim(),  // filtre de ChargeSemaine
      debut: isoJour(tDeb[r2]),     // colonne Début effectif
      fin: isoJour(tFin[r2]),       // colonne Fin calculée
      finTh: isoJour(tFinTh[r2]),   // fin théorique (indicative)
      retard: retard                // colonne Retard
    });
  }
  return res;
}

// ---------------------------------------------------------------------------
// 4. STIMULI : les scénarios de test.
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

// S8 : les 6 tâches d'exemple de ConstruireClasseur, avec l'équipe et les
// absences d'exemple. Valide la couche charge du Résumé PAR PERSONNE :
// chaque membre doit montrer la charge attendue comptée depuis le lundi
// de la semaine en cours (bug rapporté : "charges planifiées et taux de
// charge à 0" pour l'appel SANS filtre projet, corrigé par IsMissing).
var SCENARIO_RESUME = {
  nom: "S8",
  description: "Resume PAR PERSONNE sur les donnees d'exemple : charges attendues depuis la semaine en cours, taux entre 0 et 1, charge jamais superieure a la disponibilite",
  aujourdhui: "2026-12-03",
  feries: ["2026-11-11", "2026-12-25", "2027-01-01"],
  absences: [
    { prenom: "Alice", de: "2026-12-21", a: "2027-01-01", type: "Congé" },
    { prenom: "Bruno", de: "2026-11-16", a: "2026-11-17", type: "Formation" }
  ],
  membres: [
    { prenom: "Alice", capacite: 5 },
    { prenom: "Bruno", capacite: 5 },
    { prenom: "Chloé", capacite: 4 },
    { prenom: "David", capacite: 5 }
  ],
  nbSemaines: 26,
  moisTaux: 3,
  taches: [
    { prenom: "Alice", projet: "Projet Alpha", etat: "EC", avancement: 40, duree: 5, debut: "2026-11-09" },
    { prenom: "Alice", projet: "Projet Alpha", etat: "NC", avancement: 0, duree: 8, debut: null },
    { prenom: "Bruno", projet: "Projet Bêta", etat: "EC", avancement: 60, duree: 3, debut: "2026-11-11" },
    { prenom: "Chloé", projet: "Projet Alpha", etat: "NC", avancement: 0, duree: 6, debut: null },
    { prenom: "David", projet: "Projet Gamma", etat: "T", avancement: 100, duree: 2, debut: "2026-10-26" },
    { prenom: "Chloé", projet: "Projet Bêta", etat: "EC", avancement: 10, duree: 4, debut: null }
  ]
};

// Charges attendues, vérifiées à la main (aujourd'hui = jeudi 3 déc 2026,
// horizon auto = lundi 30 novembre 2026 = semaine EN COURS, 26 semaines,
// fenêtre du taux = 3 prochains mois : du 30 nov 2026 au 27 fév 2027 ;
// les tâches antérieures à la semaine en cours ne comptent plus) :
//   Alice : T1 = 9 nov -> 7 déc, T2 = 8 -> 17 déc. Couverture du 30 nov
//           au 17 déc : nov 30 + déc 1-4 (5 j) + déc 7-11 (5 j)
//           + déc 14-17 (4 j) = 14 jours.
//   Bruno : T3 = 11 nov -> 4 déc. Couverture du 30 nov au 4 déc :
//           nov 30 + déc 1-4 = 5 jours.
//   Chloé : T4 = 3 -> 10 déc (6 j), T6 chaînée = 11 -> 16 déc (reste 4 j).
//           Couverture du 3 au 16 déc : 3,4,7,8,9,10,11,14,15,16 = 10 jours.
//   David : T5 terminée = 26 -> 27 oct, antérieure à la semaine en
//           cours : 0 jour.
var CHARGES_ATTENDUES = {
  Alice: 14,
  Bruno: 5,
  "Chloé": 10,
  David: 0
};

// S9 : types d'absence écrits librement ("Congés", "congé payé") : la
// grille des absences doit quand même les compter (miroir de
// EstTypeAbsence). Semaine du lundi 7 déc : C=3 (7, 8, 10 déc),
// F=0 ; semaine du lundi 14 déc : C=0, F=1 (15 déc).
var SCENARIO_ABSENCES = {
  nom: "S9",
  description: "Types d'absence tolerants : Conges, conge paye et Formation reconnus quelle que soit la casse ou les accents",
  aujourdhui: "2026-12-03",
  feries: [],
  absences: [
    { prenom: "Zoé", de: "2026-12-07", a: "2026-12-08", type: "Congés" },
    { prenom: "Zoé", de: "2026-12-10", a: "2026-12-10", type: "congé payé" },
    { prenom: "Zoé", de: "2026-12-15", a: "2026-12-15", type: "Formation" }
  ],
  membres: [{ prenom: "Zoé", capacite: 5 }],
  nbSemaines: 26,
  taches: [
    { prenom: "Zoé", etat: "NC", avancement: 0, duree: 2, debut: "2026-12-03" }
  ]
};

// S10 : prénoms inconnus de la feuille Équipe. Les tâches planifiées dans
// l'horizon appartiennent à des personnes absentes de l'équipe (Jean,
// Marie) : la charge PAR PERSONNE est nulle partout et le diagnostic du
// Résumé doit nommer ces prénoms. La tâche d'Alice, loin dans le futur
// (juin 2028), reste hors horizon : elle ne doit rien changer.
var SCENARIO_INCONNUS = {
  nom: "S10",
  description: "Prenoms inconnus de l'equipe : charges PAR PERSONNE nulles et diagnostic nommant les prenoms concernes",
  aujourdhui: "2026-12-03",
  feries: [],
  absences: [],
  membres: [
    { prenom: "Alice", capacite: 5 },
    { prenom: "Bruno", capacite: 5 }
  ],
  nbSemaines: 26,
  taches: [
    { prenom: "Jean", projet: "Projet Delta", etat: "NC", avancement: 0, duree: 3, debut: "2026-12-03" },
    { prenom: "Marie", projet: "Projet Delta", etat: "NC", avancement: 0, duree: 4, debut: "2026-12-04" },
    { prenom: "Alice", projet: "Projet Alpha", etat: "NC", avancement: 0, duree: 2, debut: "2028-06-01" }
  ]
};

// S12 : un membre peut être sorti des statistiques de charge (mot-clé
// « exclu » en colonne C de la feuille Équipe, miroir : champ exclu).
// Éric a une tâche dans la fenêtre mais n'apparaît pas dans PAR
// PERSONNE ; Alice, non exclue, reste comptée (2 j). Valide aussi
// l'abréviation des projets (miroir de TrigrammeProjet).
var SCENARIO_EXCLU = {
  nom: "S12",
  description: "Membre exclu hors statistiques de charge ; abreviation des projets = 3 premiers caracteres des deux premiers mots",
  aujourdhui: "2026-12-03",
  feries: [],
  absences: [],
  membres: [
    { prenom: "Alice", capacite: 5 },
    { prenom: "Éric", capacite: 5, exclu: true }
  ],
  nbSemaines: 26,
  moisTaux: 3,
  taches: [
    { prenom: "Alice", projet: "Projet Alpha", etat: "NC", avancement: 0, duree: 2, debut: "2026-12-03" },
    { prenom: "Éric", projet: "Projet Gamma", etat: "NC", avancement: 0, duree: 3, debut: "2026-12-04" }
  ]
};

// ---------------------------------------------------------------------------
// 4bis. RÉSULTATS ATTENDUS du moteur (S1 à S7).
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

  // ---- S8 : Résumé PAR PERSONNE (couche charge) ----
  console.log(SCENARIO_RESUME.nom + " : " + SCENARIO_RESUME.description);
  var som = resumerEquipe(SCENARIO_RESUME);
  var s8ok = true;
  console.log("  horizon : lundi " + isoJour(som.debLundi) + ", " + som.nbSem + " semaines");
  for (var m = 0; m < som.personnes.length; m = m + 1) {
    var pers = som.personnes[m];
    var attendu = CHARGES_ATTENDUES[pers.prenom];
    var ok8 = pers.dispo > 0 && pers.taux >= 0 && pers.taux <= 1
              && pers.charge <= pers.dispo && pers.charge === attendu;
    if (!ok8) { s8ok = false; echecs = echecs + 1; }
    console.log("  " + (ok8 ? "OK   " : "ECHEC") + " " + pers.prenom
      + " : charge " + pers.charge + " j (attendu " + attendu + ")"
      + ", dispo " + pers.dispo + " j"
      + ", taux " + (Math.round(pers.taux * 1000) / 10) + " %");
  }
  console.log("  => " + (s8ok ? "conforme" : "EN ECART"));
  console.log("");

  // ---- S9 : types d'absence tolérants ----
  console.log(SCENARIO_ABSENCES.nom + " : " + SCENARIO_ABSENCES.description);
  var cal9 = calendrier(SCENARIO_ABSENCES);
  var s9ok = true;
  var attentes9 = [
    { semaine: "2026-12-07", type: "Congé", attendu: 3 },
    { semaine: "2026-12-07", type: "Formation", attendu: 0 },
    { semaine: "2026-12-14", type: "Congé", attendu: 0 },
    { semaine: "2026-12-14", type: "Formation", attendu: 1 }
  ];
  for (var e = 0; e < attentes9.length; e = e + 1) {
    var ex = attentes9[e];
    var lundi9 = numeroJour(ex.semaine);
    var n9 = joursAbsence(cal9, "Zoé", lundi9, lundi9 + 4, ex.type);
    var ok9 = n9 === ex.attendu;
    if (!ok9) { s9ok = false; echecs = echecs + 1; }
    console.log("  " + (ok9 ? "OK   " : "ECHEC") + " semaine du " + ex.semaine
      + " : " + ex.type + " = " + n9 + " j (attendu " + ex.attendu + ")");
  }
  // EstAbsent ignore le type : les 4 jours d'absence (7, 8, 10 et 15 déc)
  // rendent Zoé indisponible
  var indispo9 = 0;
  for (var d9 = numeroJour("2026-12-07"); d9 <= numeroJour("2026-12-18"); d9 = d9 + 1) {
    if (cal9.estAbsent("Zoé", d9)) { indispo9 = indispo9 + 1; }
  }
  var okIndispo = indispo9 === 4;
  if (!okIndispo) { s9ok = false; echecs = echecs + 1; }
  console.log("  " + (okIndispo ? "OK   " : "ECHEC")
    + " EstAbsent ignore le type : " + indispo9 + " jours d'absence sur les 2 semaines (attendu 4)");
  console.log("  => " + (s9ok ? "conforme" : "EN ECART"));
  console.log("");

  // ---- S10 : diagnostic des prénoms inconnus de l'équipe ----
  console.log(SCENARIO_INCONNUS.nom + " : " + SCENARIO_INCONNUS.description);
  var diag10 = diagnostiquer(SCENARIO_INCONNUS);
  var s10ok = true;
  var attInconnus = "Jean,Marie";   // ordre du tableau de saisie, dédoublonné
  var inconnus10 = diag10.inconnus.join(",");
  var ok10 = diag10.branche === "inconnus" && inconnus10 === attInconnus;
  if (!ok10) { s10ok = false; echecs = echecs + 1; }
  console.log("  " + (ok10 ? "OK   " : "ECHEC") + " diagnostic : branche « "
    + diag10.branche + " », prénoms inconnus «" + inconnus10
    + "» (attendu : inconnus, «" + attInconnus + "»)");
  for (var p10 = 0; p10 < diag10.personnes.length; p10 = p10 + 1) {
    var pers10 = diag10.personnes[p10];
    var okP10 = pers10.charge === 0 && pers10.dispo > 0;
    if (!okP10) { s10ok = false; echecs = echecs + 1; }
    console.log("  " + (okP10 ? "OK   " : "ECHEC") + " " + pers10.prenom
      + " : charge " + pers10.charge + " j (attendu 0), dispo " + pers10.dispo + " j");
  }
  // S8 doit rester au vert : données d'exemple, tout est connu
  var diag8 = diagnostiquer(SCENARIO_RESUME);
  var ok8d = diag8.branche === "ok";
  if (!ok8d) { s10ok = false; echecs = echecs + 1; }
  console.log("  " + (ok8d ? "OK   " : "ECHEC")
    + " S8 (données d'exemple) : diagnostic « " + diag8.branche + " » (attendu : ok)");
  console.log("  => " + (s10ok ? "conforme" : "EN ECART"));
  console.log("");

  // ---- S11 : équivalence pleine plage / somme par semaine ----
  console.log("S11 : Equivalence charge pleine plage, somme par semaines et passe unique ChargesParSemaine ; invariant debut <= fin");
  var som11 = resumerEquipe(SCENARIO_RESUME);
  var res11 = recalculer(SCENARIO_RESUME);
  var cal11 = calendrier(SCENARIO_RESUME);
  var s11ok = true;
  for (var m11 = 0; m11 < som11.personnes.length; m11 = m11 + 1) {
    var p11 = som11.personnes[m11].prenom;
    var finG11 = som11.debLundi + 7 * som11.nbSem - 1;
    var pleine11 = chargeSemaine(cal11, res11, p11, som11.debLundi, finG11);
    var sommeSem11 = 0;
    for (var w11 = 0; w11 < som11.nbSem; w11 = w11 + 1) {
      sommeSem11 = sommeSem11 + chargeSemaine(cal11, res11, p11, som11.debLundi + 7 * w11, som11.debLundi + 7 * w11 + 4);
    }
    var tabSem11 = chargesParSemaine(cal11, res11, p11, som11.debLundi, som11.nbSem);
    var sommeTab11 = 0;
    for (var w11b = 0; w11b < som11.nbSem; w11b = w11b + 1) {
      sommeTab11 = sommeTab11 + tabSem11[w11b];
    }
    // Fenêtre des X prochains mois (miroir du PAR PERSONNE) : la
    // charge fenêtrée est égale à la somme des semaines tronquées
    // et à la ligne du Résumé
    var fen11 = chargeSemaine(cal11, res11, p11, som11.debLundi, som11.finTaux);
    var sommeFen11 = 0;
    for (var w11c = 0; w11c < som11.nbSem; w11c = w11c + 1) {
      var lu11 = som11.debLundi + 7 * w11c;
      if (lu11 > som11.finTaux) { break; }
      sommeFen11 = sommeFen11 + chargeSemaine(cal11, res11, p11, lu11, Math.min(lu11 + 4, som11.finTaux));
    }
    var okP11 = pleine11 === sommeSem11 && pleine11 === sommeTab11
      && fen11 === sommeFen11 && fen11 === som11.personnes[m11].charge;
    if (!okP11) { s11ok = false; echecs = echecs + 1; }
    console.log("  " + (okP11 ? "OK   " : "ECHEC") + " " + p11
      + " : pleine plage " + pleine11 + " j = somme par semaines " + sommeSem11
      + " j = passe unique " + sommeTab11 + " j ; fenetre " + fen11 + " j = " + sommeFen11 + " j");
  }
  var incoherents11 = 0;
  for (var i11 = 0; i11 < res11.length; i11 = i11 + 1) {
    if (numeroJour(res11[i11].debut) > numeroJour(res11[i11].fin)) {
      incoherents11 = incoherents11 + 1;
    }
  }
  var okI11 = incoherents11 === 0;
  if (!okI11) { s11ok = false; echecs = echecs + 1; }
  console.log("  " + (okI11 ? "OK   " : "ECHEC") + " invariant : "
    + (res11.length - incoherents11) + "/" + res11.length
    + " taches avec debut <= fin");
  console.log("  => " + (s11ok ? "conforme" : "EN ECART"));
  console.log("");

  // ---- S12 : membre exclu + abréviation des projets ----
  console.log(SCENARIO_EXCLU.nom + " : " + SCENARIO_EXCLU.description);
  var som12 = resumerEquipe(SCENARIO_EXCLU);
  var s12ok = true;
  var nP12 = 0;
  var eric12 = false;
  var chargeAlice12 = -1;
  for (var m12 = 0; m12 < som12.personnes.length; m12 = m12 + 1) {
    nP12 = nP12 + 1;
    if (som12.personnes[m12].prenom === "Éric") { eric12 = true; }
    if (som12.personnes[m12].prenom === "Alice") { chargeAlice12 = som12.personnes[m12].charge; }
  }
  var okM12 = nP12 === 1 && !eric12 && chargeAlice12 === 2;
  if (!okM12) { s12ok = false; echecs = echecs + 1; }
  console.log("  " + (okM12 ? "OK   " : "ECHEC") + " membres statistiques : "
    + nP12 + " ligne(s) (attendu 1 : Alice, Éric exclu), charge Alice "
    + chargeAlice12 + " j (attendu 2)");
  var attTr12 = [
    ["Projet Alpha", "Pro Alp"],
    ["Refonte Site-Web", "Ref Sit"],
    ["Projet - Bêta", "Pro Bêt"],
    ["Alpha", "Alp"],
    ["A-B-C", "A B"]
  ];
  for (var tr12 = 0; tr12 < attTr12.length; tr12 = tr12 + 1) {
    var obt12 = trigrammeProjet(attTr12[tr12][0]);
    var okT12 = obt12 === attTr12[tr12][1];
    if (!okT12) { s12ok = false; echecs = echecs + 1; }
    console.log("  " + (okT12 ? "OK   " : "ECHEC") + " abréviation « "
      + attTr12[tr12][0] + " » -> « " + obt12 + " » (attendu « "
      + attTr12[tr12][1] + " »)");
  }
  console.log("  => " + (s12ok ? "conforme" : "EN ECART"));
  console.log("");

  var total = SCENARIOS.length + 5;
  if (echecs === 0) {
    console.log(total + "/" + total + " scenarios conformes : BANC DE TEST REUSSI");
  } else {
    console.log((total - echecs) + "/" + total + " scenarios conformes : " + echecs + " EN ECHEC");
  }
  return echecs === 0;
}

var BANC_OK = principal();
if (!BANC_OK && typeof process !== "undefined" && typeof process.exit === "function") {
  process.exit(1);
}
