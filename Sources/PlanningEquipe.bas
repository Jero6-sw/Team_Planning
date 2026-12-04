Attribute VB_Name = "M_PlanningEquipe"

Option Explicit

'====================================================================================
'  PLANNING D'ÉQUIPE - Module VBA unique
'------------------------------------------------------------------------------------
'  MACROS A UTILISER (Alt+F8) :
'    - ConstruireClasseur : construit les 5 feuilles du classeur (à exécuter 1 fois)
'    - MajTout            : recalcule les tâches et met à jour Charge et Résumé
'    - AjouterFeriesAnnee : ajoute les jours fériés français d'une année donnée
'
'  FEUILLES GÉRÉES :
'    Saisie       : 1 ligne = 1 tâche (prénom, projet, description, durée...)
'    Charge       : grille de charge par personne et par semaine (vision couleur,
'                   trigrammes des projets traités dans chaque case)
'    Résumé       : résumé numérique (personnes, projets, semaines, tâches)
'    Équipe       : membres, absences (congés / formations), paramètres
'    Jours Fériés : jours fériés France + jours exceptionnels (ponts...)
'
'  RÈGLES DE CALCUL :
'    - Jour disponible = lundi à vendredi, hors jours fériés, hors absences
'      de la personne (congés, formations, autre)
'    - Dans Saisie, un Début laissé vide = la tâche s'enchaîne après la fin
'      de la tâche précédente de la même personne (ordre du tableau)
'    - Fin calculée = projection tenant compte d'aujourd'hui et de
'      l'avancement : tâche en cours = reste à faire (durée x (100 - av) %)
'      depuis aujourd'hui ; non commencée dont le début est dépassé =
'      durée complète depuis aujourd'hui ; autres cas = fin théorique
'      (début + durée en jours disponibles)
'    - 100 % maximum par personne : si plusieurs tâches d'une même
'      personne se chevauchent, elles se partagent ses jours disponibles
'      (2 tâches simultanées = 50 % chacune, donc 2 fois plus longtemps,
'      3 tâches = 33 % chacune, etc.) ; les fins calculées en tiennent
'      compte et la charge compte chaque jour couvert une seule fois
'    - Retard = écart en jours ouvrés entre la fin calculée et la fin théorique
'    - Mise en évidence (Saisie) : lignes terminées grisées, tâches en
'      cours en texte bleu, cellule État en orange si une tâche non
'      commencée a dépassé sa date de début, cellules Avancement et État
'      en rouge si l'état contredit l'avancement
'    - Charge d'une semaine = jours disponibles couverts par au moins une
'      tâche (un jour chevauché par plusieurs tâches ne compte qu'une fois),
'      ramenés à la capacité de la personne (colonne Capacité de la feuille Équipe)
'
'  COMPATIBILITÉ (syntaxe vérifiée) :
'    - Vérifié : Microsoft 365, Office 2024, Excel 2016 / 2019 / 2021
'      (Excel desktop Windows, 32 et 64 bits)
'    - Le module n'utilise que des instructions VBA et des constantes Excel
'      standard (xlValidateList, xlCellValue, xlGreater, xlBetween, etc.)
'    - Non concerné : Excel Online et Excel mobile (les macros n'y tournent pas)
'
'  ENCODAGE DU FICHIER :
'    - PlanningEquipe.bas : encodage ANSI (Windows-1252), fins de ligne CRLF,
'      à importer directement dans VBE (Fichier > Importer un fichier) ;
'      les accents sont préservés à l'import
'    - PlanningEquipe_UTF8.bas : même code en UTF-8 pour lecture et copier-coller
'      depuis github.com (ne pas copier la ligne "Attribute VB_Name" dans ce cas)
'====================================================================================

'--------------------------------------------------------------------------------
' Constantes et couleurs
'--------------------------------------------------------------------------------
Private Const SH_SAI As String = "Saisie"
Private Const SH_CHA As String = "Charge"
Private Const SH_RES As String = "Résumé"
Private Const SH_EQ As String = "Équipe"
Private Const SH_FER As String = "Jours Fériés"

Private Const ETAT_NC As String = "Non commencée"
Private Const ETAT_EC As String = "En cours"
Private Const ETAT_T As String = "Terminée"

' Tolerance de comparaison des restes a faire (doubles en cours de simulation)
Private Const EPS_TRAVAIL As Double = 0.000001

' Couleurs de la grille de charge : modifiez les valeurs dans InitCouleurs
Private coulVertClair As Long
Private coulVert As Long
Private coulOrange As Long
Private coulRouge As Long
Private coulConge As Long
Private coulFormation As Long
Private coulIndispo As Long

' Couleurs de mise en évidence des tâches (feuille Saisie) : InitCouleurs
Private coulFondTerminee As Long      ' fond des lignes terminées (gris)
Private coulTexteTerminee As Long     ' texte des lignes terminées
Private coulTexteEnCours As Long      ' texte des lignes en cours (bleu)
Private coulFondDebutDepasse As Long  ' état orange : non commencée alors que le début est dépassé
Private coulFondIncoherent As Long    ' fond rouge : état / avancement contradictoires
Private coulTexteIncoherent As Long   ' texte des cellules contradictoires

Private Sub InitCouleurs()
    coulVertClair = RGB(221, 245, 221)   ' sous-charge
    coulVert = RGB(198, 239, 206)         ' charge correcte (jusqu'à 100%)
    coulOrange = RGB(255, 217, 150)       ' surcharge modérée
    coulRouge = RGB(255, 160, 160)       ' surcharge élevée
    coulConge = RGB(180, 210, 255)        ' congé
    coulFormation = RGB(215, 185, 240)    ' formation
    coulIndispo = RGB(217, 217, 217)     ' semaine sans aucun jour disponible
    ' Mise en évidence des tâches (feuille Saisie)
    coulFondTerminee = RGB(217, 217, 217)    ' lignes terminées : fond gris clair
    coulTexteTerminee = RGB(128, 128, 128)   ' lignes terminées : texte gris
    coulTexteEnCours = RGB(0, 112, 192)      ' lignes en cours : texte bleu
    coulFondDebutDepasse = RGB(255, 192, 0)  ' état orange : démarrage en retard
    coulFondIncoherent = RGB(255, 199, 206)  ' état / avancement incohérents : rouge clair
    coulTexteIncoherent = RGB(156, 0, 6)     ' texte rouge foncé associé
End Sub

'--------------------------------------------------------------------------------
' Accès aux feuilles et au tableau de saisie
'--------------------------------------------------------------------------------
Private Function Feuille(nom As String) As Worksheet
    On Error Resume Next
    Set Feuille = ThisWorkbook.Worksheets(nom)
    On Error GoTo 0
End Function

Private Function FeuilleReq(nom As String) As Worksheet
    Set FeuilleReq = Feuille(nom)
    If FeuilleReq Is Nothing Then
        Err.Raise vbObjectError + 513, , _
            "La feuille '" & nom & "' est introuvable. Exécutez d'abord la macro ConstruireClasseur."
    End If
End Function

Private Function TableSaisie() As ListObject
    Dim s As Worksheet
    Set s = Feuille(SH_SAI)
    If Not s Is Nothing Then
        On Error Resume Next
        Set TableSaisie = s.ListObjects("TblSaisie")
        On Error GoTo 0
    End If
End Function

'--------------------------------------------------------------------------------
' Petites fonctions utilitaires
'--------------------------------------------------------------------------------
Private Function NumOr(c As Range, def As Double) As Double
    If IsEmpty(c.Value) Then
        NumOr = def
    ElseIf IsNumeric(c.Value) Then
        NumOr = CDbl(c.Value)
    Else
        NumOr = def
    End If
End Function

'--------------------------------------------------------------------------------
' ASTUCE VBA : COMMENT VBA STOCKE LES DATES (bloc à lire une fois, utile
' pour comprendre toutes les manipulations de dates du module)
'
' En VBA, une valeur de type Date est en réalité stockée comme un Double
' (un nombre à virgule flottante) :
'   - la partie ENTIÈRE représente le nombre de jours écoulés depuis le
'     30/12/1899 (origine du calendrier VBA) : 45728 = 24/11/2025 ;
'   - la partie DÉCIMALE représente l'heure du jour en fraction de 24 h :
'     0,5 = 12h00, 0,25 = 06h00, 0,75 = 18h00.
' Exemple : 45728,75 = le 24/11/2025 à 18h00.
'
' Trois conséquences utilisées partout dans ce module :
'
' 1) COMPARER DES DATES = COMPARER DES NOMBRES. Une Date passée à une
'    fonction dont le paramètre est ByVal et attend un Double est
'    convertie automatiquement, sans perte ni arrondi (l'affectation
'    inverse Double vers Date est sans perte également). ATTENTION :
'    en ByRef (mode par défaut en VBA), la conversion n'a PAS lieu :
'    VBA exige que la variable passée soit exactement du type du
'    paramètre, sinon la compilation échoue avec l'erreur
'    "Incompatibilité de type ByRef" ("ByRef argument type mismatch").
'    C'est pourquoi MinD et MaxD ci-dessous déclarent leurs paramètres
'    ByVal As Double : elles servent aussi bien à resserrer des
'    intervalles de dates (MaxD(deb, d1), MinD(fin, d2)) qu'à plafonner
'    des nombres (MinD(joursDispo, capacite)), et ByVal accepte les
'    deux grâce à la conversion implicite Date -> Double.
'
' 2) INT(DATE) SUPPRIME L'HEURE ET GARDE LE JOUR. Int(45728,75) = 45728,
'    soit le 24/11/2025 à 00h00. Indispensable car une cellule saisie
'    "24/11/2025 08:00" vaut en réalité 45728,333... : sans cette mise à
'    minuit, un test "d <= fin" échouerait le jour de fin, et le premier
'    jour d'une tâche commençant à 08h00 ne serait pas compté. C'est ce
'    que font tous les Int(CDate(...)) du module. (Int arrondit vers le
'    bas : valable pour les dates après 1900, ce qui est toujours le
'    cas ici.)
'
' 3) ADDITIONS ET SOUSTRACTIONS DE DATES = OPÉRATIONS NUMÉRIQUES.
'    d + 1 ajoute un jour entier, (d - lundi) renvoie l'écart en jours,
'    et une boucle "For d = d1 To d2" parcourt les jours un par un (le
'    compteur, un Double, est incrémenté de 1 à chaque tour, soit 1 jour).
'--------------------------------------------------------------------------------
Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    ' Le minimum de deux valeurs. Les paramètres sont des Double et non
    ' des Date car cette fonction sert aussi bien aux dates que aux
    ' nombres (capacite), et ByVal car on ne peut passer une variable
    ' Date à un paramètre Double qu'en ByVal : en ByRef (mode par
    ' défaut), VBA refuserait à la compilation avec "Incompatibilité
    ' de type ByRef". La conversion Date -> Double est sans perte
    ' (voir le bloc "ASTUCE VBA" ci-dessus).
    ' MinD(fin, d2) = la plus ancienne des deux bornes.
    If a < b Then MinD = a Else MinD = b
End Function

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    ' Le maximum de deux valeurs. Même principe que MinD : ByVal As
    ' Double pour accepter indifféremment des Dates (converties sans
    ' perte) et des nombres, ce qui serait refusé en ByRef.
    ' MaxD(deb, d1) = la plus récente des deux bornes.
    If a > b Then MaxD = a Else MaxD = b
End Function

Public Function SemaineISO(d As Date) As Long
    ' Numéro de semaine ISO (semaines du lundi au dimanche)
    Dim jan4 As Date, lundi1 As Date
    jan4 = DateSerial(Year(d), 1, 4)
    lundi1 = jan4 - (Weekday(jan4, vbMonday) - 1)
    If d < lundi1 Then
        SemaineISO = SemaineISO(DateSerial(Year(d) - 1, 12, 28))
    Else
        ' (d - lundi1) : soustraire deux Dates renvoie l'écart en jours
        ' (chaque Date est convertie en Double, voir "ASTUCE VBA").
        ' \ 7 : division entière, donc le nombre de semaines complètes
        ' écoulées depuis le lundi de la semaine 1.
        SemaineISO = (d - lundi1) \ 7 + 1
    End If
End Function

'--------------------------------------------------------------------------------
' Calculs de jours : fériés, absences, jours disponibles
'--------------------------------------------------------------------------------
Public Function EstFerie(d As Date) As Boolean
    Dim s As Worksheet, i As Long, last As Long
    Set s = Feuille(SH_FER)
    If s Is Nothing Then Exit Function
    last = s.Cells(s.Rows.Count, 1).End(xlUp).Row
    For i = 3 To last
        If IsDate(s.Cells(i, 1).Value) Then
            ' Int(...) : l'heure éventuelle de la cellule est supprimée
            ' pour comparer deux jours entiers entre eux (voir "ASTUCE VBA")
            If Int(CDate(s.Cells(i, 1).Value)) = d Then
                EstFerie = True
                Exit Function
            End If
        End If
    Next i
End Function

Public Function EstAbsent(prenom As String, d As Date) As Boolean
    Dim s As Worksheet, i As Long, last As Long
    Set s = Feuille(SH_EQ)
    If s Is Nothing Then Exit Function
    last = s.Cells(s.Rows.Count, 6).End(xlUp).Row
    For i = 3 To last
        If Len(Trim$(CStr(s.Cells(i, 6).Value))) > 0 Then
            If StrComp(Trim$(CStr(s.Cells(i, 6).Value)), prenom, vbTextCompare) = 0 Then
                If IsDate(s.Cells(i, 8).Value) And IsDate(s.Cells(i, 9).Value) Then
                    ' Bornes d'absence mises à minuit (Int supprime
                    ' l'heure) : le jour de début et le jour de fin
                    ' comptent entièrement.
                    If d >= Int(CDate(s.Cells(i, 8).Value)) And d <= Int(CDate(s.Cells(i, 9).Value)) Then
                        EstAbsent = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

Public Function JourDispo(prenom As String, d As Date) As Boolean
    If Weekday(d, vbMonday) > 5 Then Exit Function          ' samedi / dimanche
    If EstFerie(d) Then Exit Function                        ' jour férié
    If EstAbsent(prenom, d) Then Exit Function               ' congé / formation
    JourDispo = True
End Function

Public Function JoursDispoEntre(prenom As String, d1 As Date, d2 As Date) As Double
    Dim d As Date, n As Double
    If d2 < d1 Then Exit Function
    ' Boucle For sur une Date : le compteur est incrémenté de 1 à chaque
    ' tour, c'est-à-dire d'un jour entier (une Date est un Double, voir
    ' le bloc "ASTUCE VBA").
    For d = d1 To d2
        If JourDispo(prenom, d) Then n = n + 1
    Next d
    JoursDispoEntre = n
End Function

Public Function JoursOuvresEntre(d1 As Date, d2 As Date) As Long
    ' Jours ouvrés hors week-ends et jours fériés (sans tenir compte des absences)
    Dim d As Date, n As Long
    If d2 < d1 Then Exit Function
    For d = d1 To d2
        If Weekday(d, vbMonday) <= 5 Then
            If Not EstFerie(d) Then n = n + 1
        End If
    Next d
    JoursOuvresEntre = n
End Function

Public Function ProchainJourDispo(prenom As String, d As Date) As Date
    Dim x As Date, garde As Long
    x = d
    Do While Not JourDispo(prenom, x)
        ' + 1 sur une Date = + 1 jour entier (le Double est incrémenté de 1)
        x = x + 1
        garde = garde + 1
        If garde > 365 Then Exit Do
    Loop
    ProchainJourDispo = x
End Function

Public Function FinTache(prenom As String, debut As Date, duree As Long) As Date
    ' Renvoie la date de fin : duree jours disponibles en comptant le jour de début
    Dim d As Date, n As Long
    d = ProchainJourDispo(prenom, debut)
    If duree <= 0 Then
        FinTache = d
        Exit Function
    End If
    Do While n < duree
        If JourDispo(prenom, d) Then n = n + 1
        If n < duree Then d = d + 1   ' + 1 = un jour entier (voir "ASTUCE VBA")
    Loop
    FinTache = d
End Function

'--------------------------------------------------------------------------------
' Lecture de la configuration (feuille Équipe)
'--------------------------------------------------------------------------------
Private Function ListeMembres() As Variant
    Dim s As Worksheet, last As Long, i As Long, n As Long
    Dim res() As Variant
    Set s = Feuille(SH_EQ)
    If s Is Nothing Then Exit Function
    last = s.Cells(s.Rows.Count, 1).End(xlUp).Row
    If last < 3 Then Exit Function
    ReDim res(1 To last - 2)
    For i = 3 To last
        If Len(Trim$(CStr(s.Cells(i, 1).Value))) > 0 Then
            n = n + 1
            res(n) = Trim$(CStr(s.Cells(i, 1).Value))
        End If
    Next i
    If n = 0 Then Exit Function
    If n < last - 2 Then ReDim Preserve res(1 To n)
    ListeMembres = res
End Function

Private Function MembreConnu(prenom As String) As Boolean
    ' Vrai si le prénom figure dans la liste des membres de la feuille
    ' Équipe (comparaison sans casse). Une tâche dont le prénom est
    ' inconnu de l'équipe ne peut entrer dans AUCUNE charge : ni la
    ' grille Charge ni le Résumé ne peuvent la rattacher à une personne.
    ' D'où le signalement en rouge dans la feuille Saisie : c'est la
    ' cause la plus fréquente de « charges à 0 » partout.
    Dim membres As Variant, i As Long
    membres = ListeMembres()
    If IsArray(membres) Then
        For i = 1 To UBound(membres)
            If StrComp(prenom, CStr(membres(i)), vbTextCompare) = 0 Then
                MembreConnu = True
                Exit Function
            End If
        Next i
    End If
End Function

Private Function Capacite(prenom As String) As Double
    ' Capacité hebdomadaire de la personne (colonne B de la feuille Équipe)
    Dim s As Worksheet, last As Long, i As Long
    Dim cap As Double
    Set s = Feuille(SH_EQ)
    If s Is Nothing Then
        Capacite = 5
        Exit Function
    End If
    cap = NumOr(s.Range("M6"), 5)
    last = s.Cells(s.Rows.Count, 1).End(xlUp).Row
    For i = 3 To last
        If StrComp(Trim$(CStr(s.Cells(i, 1).Value)), prenom, vbTextCompare) = 0 Then
            cap = NumOr(s.Cells(i, 2), cap)
            Exit For
        End If
    Next i
    Capacite = cap
End Function

Private Function MembreExclu(prenom As String) As Boolean
    ' Vrai si la colonne C (Rôle / Notes) de la ligne du membre dans la
    ' feuille Équipe contient le mot-clé « exclu » (casse et accents
    ' ignorés, comme pour les types d'absence). La personne continue
    ' d'être planifiée dans Saisie, mais n'entre dans AUCUNE statistique
    ' de charge : pas de ligne dans la grille Charge, pas de ligne dans
    ' le Résumé PAR PERSONNE, pas de contribution aux totaux PAR
    ' SEMAINE ni aux charges PAR PROJET.
    Dim s As Worksheet, last As Long, i As Long
    Set s = Feuille(SH_EQ)
    If s Is Nothing Then Exit Function
    last = s.Cells(s.Rows.Count, 1).End(xlUp).Row
    For i = 3 To last
        If StrComp(Trim$(CStr(s.Cells(i, 1).Value)), prenom, vbTextCompare) = 0 Then
            If InStr(1, NormaliserType(CStr(s.Cells(i, 3).Value)), "exclu") > 0 Then
                MembreExclu = True
            End If
            Exit Function
        End If
    Next i
End Function

Private Function MoisTaux() As Long
    ' Fenêtre du tableau PAR PERSONNE du Résumé : nombre de PROCHAINS
    ' MOIS pris en compte pour la charge, la disponibilité et le taux
    ' (paramètre M7 de la feuille Équipe, 3 mois par défaut). La
    ' fenêtre part du lundi de début de la grille.
    Dim s As Worksheet
    Set s = Feuille(SH_EQ)
    If s Is Nothing Then
        MoisTaux = 3
        Exit Function
    End If
    MoisTaux = CLng(NumOr(s.Range("M7"), 3))
    If MoisTaux < 1 Then MoisTaux = 1
    If MoisTaux > 24 Then MoisTaux = 24
End Function

Private Function NormaliserType(txt As String) As String
    ' Texte en minuscules, sans accents : "Congés" et "congé" donnent
    ' tous deux "conge". La saisie du type d'absence dans la feuille
    ' Équipe est en partie libre (liste déroulante proposée mais non
    ' imposée au collage) : la comparaison ne doit donc dépendre ni
    ' de la casse ni des accents.
    Dim t As String
    t = LCase$(Trim$(txt))
    t = Replace(t, "é", "e"): t = Replace(t, "è", "e"): t = Replace(t, "ê", "e")
    t = Replace(t, "ë", "e")
    t = Replace(t, "à", "a"): t = Replace(t, "â", "a")
    t = Replace(t, "î", "i"): t = Replace(t, "ï", "i")
    t = Replace(t, "ô", "o")
    t = Replace(t, "ù", "u"): t = Replace(t, "û", "u"): t = Replace(t, "ü", "u")
    t = Replace(t, "ç", "c")
    NormaliserType = t
End Function

Private Function EstTypeAbsence(txt As String, typ As String) As Boolean
    ' Vrai si le type saisi correspond au type demandé, sans tenir
    ' compte de la casse, des accents ni d'un complément de texte :
    ' "Congés", "congé payé" ou "CONGÉ" correspondent tous à "Congé"
    Dim s1 As String, s2 As String
    s1 = NormaliserType(txt)
    s2 = NormaliserType(typ)
    EstTypeAbsence = (Len(s1) > 0 And Len(s2) > 0 And Left$(s1, Len(s2)) = s2)
End Function

Private Function JoursAbsence(prenom As String, d1 As Date, d2 As Date, typ As String) As Double
    ' Nombre de jours d'absence du type demandé entre d1 et d2 (hors week-ends et fériés)
    Dim s As Worksheet, i As Long, last As Long
    Dim a As Date, b As Date, d As Date, n As Double
    Set s = Feuille(SH_EQ)
    If s Is Nothing Then Exit Function
    last = s.Cells(s.Rows.Count, 6).End(xlUp).Row
    For i = 3 To last
        If StrComp(Trim$(CStr(s.Cells(i, 6).Value)), prenom, vbTextCompare) = 0 Then
            If EstTypeAbsence(CStr(s.Cells(i, 7).Value), typ) Then
                If IsDate(s.Cells(i, 8).Value) And IsDate(s.Cells(i, 9).Value) Then
                    ' Bornes d'absence ramenées à minuit (Int supprime l'heure)
                    a = Int(CDate(s.Cells(i, 8).Value))
                    b = Int(CDate(s.Cells(i, 9).Value))
                    If a <= d2 And b >= d1 Then
                        ' Intersection des intervalles [a;b] et [d1;d2] :
                        ' MaxD retient la borne la plus tardive, MinD la plus
                        ' ancienne. Les Dates sont converties en Double pour
                        ' l'appel : la comparaison est identique (voir
                        ' "ASTUCE VBA"), et la boucle For avance ensuite
                        ' jour par jour.
                        For d = MaxD(a, d1) To MinD(b, d2)
                            If Weekday(d, vbMonday) <= 5 Then
                                If Not EstFerie(d) Then n = n + 1
                            End If
                        Next d
                    End If
                End If
            End If
        End If
    Next i
    JoursAbsence = n
End Function

Private Function AutoDebutGrille() As Date
    ' Début automatique de la grille : la semaine EN COURS. Horizon
    ' ramène ensuite au lundi : la grille commence au lundi de la
    ' semaine d'aujourd'hui, les semaines passées ne sont plus
    ' affichées et les charges (Résumé, grille Charge) ne comptent que
    ' depuis ce lundi. Une date explicite en M2 de la feuille Équipe
    ' prime toujours sur ce comportement automatique.
    AutoDebutGrille = Date
End Function

Private Sub Horizon(ByRef debLundi As Date, ByRef nbSem As Long, _
                    ByRef seuilBas As Double, ByRef seuilHaut As Double)
    ' Lit les paramètres de la feuille Équipe (cellules M2 à M6)
    Dim sEq As Worksheet, v As Variant, dt As Date
    Set sEq = FeuilleReq(SH_EQ)
    seuilBas = NumOr(sEq.Range("M4"), 80) / 100
    If seuilBas <= 0 Then seuilBas = 0.8
    seuilHaut = NumOr(sEq.Range("M5"), 120) / 100
    If seuilHaut <= 1 Then seuilHaut = 1.2
    nbSem = CLng(NumOr(sEq.Range("M3"), 26))
    If nbSem < 1 Then nbSem = 1
    If nbSem > 104 Then nbSem = 104
    v = sEq.Range("M2").Value
    If Not IsEmpty(v) And IsDate(v) Then
        ' M2 peut contenir une date accompagnée d'une heure : on ne garde
        ' que le jour (Int supprime la partie décimale = l'heure).
        dt = Int(CDate(v))
    Else
        dt = AutoDebutGrille()
    End If
    ' Retour au lundi : on recule du nombre de jours écoulés depuis lundi
    ' (soustraction de Dates = écart en jours, voir "ASTUCE VBA")
    debLundi = dt - (Weekday(dt, vbMonday) - 1)
End Sub

Private Function ChargeSemaine(prenom As String, d1 As Date, d2 As Date, _
                               Optional projet As Variant) As Double
    ' Charge planifiée de la personne entre d1 et d2. Avec le partage de
    ' capacité (100 % maximum par personne), un jour disponible ne compte
    ' qu'UNE seule fois, même si plusieurs tâches se chevauchent ce
    ' jour-là. Si "projet" est fourni, seules les tâches de ce projet
    ' sont prises en compte.
    Dim lo As ListObject, r As Long
    Dim d As Date, deb As Date, fin As Date, couvert As Boolean
    Dim prjF As String, tousProjets As Boolean
    ' L'argument "projet" est OPTIONAL : absent (IsMissing) ou vide, la
    ' charge couvre TOUS les projets de la personne. On le convertit en
    ' texte UNE SEULE FOIS, avant les boucles : CStr sur un argument
    ' OMIS doit être évité (l'état Missing n'est pas Empty, la
    ' comparaison ne correspondait alors à aucune tâche : c'était le
    ' bug des « charges à 0 » du tableau PAR PERSONNE, qui appelle
    ' ChargeSemaine SANS filtre projet alors que PAR PROJET le passe).
    tousProjets = True
    If Not IsMissing(projet) Then
        If Not IsEmpty(projet) Then
            prjF = CStr(projet)
            tousProjets = False
        End If
    End If
    Set lo = TableSaisie()
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    For d = d1 To d2
        If JourDispo(prenom, d) Then
            couvert = False
            For r = 1 To lo.DataBodyRange.Rows.Count
                If couvert Then Exit For
                If StrComp(Trim$(CStr(lo.DataBodyRange.Cells(r, 2).Value)), prenom, vbTextCompare) = 0 Then
                    If tousProjets Or _
                       StrComp(Trim$(CStr(lo.DataBodyRange.Cells(r, 3).Value)), prjF, vbTextCompare) = 0 Then
                        If IsDate(lo.DataBodyRange.Cells(r, 7).Value) And IsDate(lo.DataBodyRange.Cells(r, 8).Value) Then
                            ' Bornes de tâche ramenées au jour entier
                            ' (Int supprime l'heure éventuelle)
                            deb = Int(CDate(lo.DataBodyRange.Cells(r, 7).Value))
                            fin = Int(CDate(lo.DataBodyRange.Cells(r, 8).Value))
                            If deb <= d And d <= fin Then couvert = True
                        End If
                    End If
                End If
            Next r
            If couvert Then ChargeSemaine = ChargeSemaine + 1
        End If
    Next d
End Function

Private Sub ChargesParSemaine(prenom As String, debLundi As Date, nbSem As Long, _
                              ByRef charges() As Double)
    ' Charge de la personne pour CHAQUE semaine de l'horizon (indices
    ' 0 à nbSem-1), en une seule passe jour par jour sur la plage
    ' complète : chaque jour disponible couvert par au moins une tâche
    ' crédite la semaine qui le contient. Équivalent à nbSem appels à
    ' ChargeSemaine (un par semaine), mais la couverture n'est balayée
    ' qu'une seule fois, exactement comme l'appel pleine plage qui
    ' alimente le tableau PAR PROJET du Résumé.
    Dim lo As ListObject, r As Long, i As Long
    Dim d As Date, deb As Date, fin As Date, couvert As Boolean
    ReDim charges(0 To nbSem - 1)
    Set lo = TableSaisie()
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    For d = debLundi To debLundi + 7 * nbSem - 1
        If JourDispo(prenom, d) Then
            couvert = False
            For r = 1 To lo.DataBodyRange.Rows.Count
                If couvert Then Exit For
                If StrComp(Trim$(CStr(lo.DataBodyRange.Cells(r, 2).Value)), prenom, vbTextCompare) = 0 Then
                    If IsDate(lo.DataBodyRange.Cells(r, 7).Value) And IsDate(lo.DataBodyRange.Cells(r, 8).Value) Then
                        ' Bornes de tâche ramenées au jour entier
                        deb = Int(CDate(lo.DataBodyRange.Cells(r, 7).Value))
                        fin = Int(CDate(lo.DataBodyRange.Cells(r, 8).Value))
                        If deb <= d And d <= fin Then couvert = True
                    End If
                End If
            Next r
            If couvert Then
                ' Numéro de la semaine du jour : écart en jours depuis
                ' le lundi de départ, divisé par 7 (division entière)
                i = CLng(d - debLundi) \ 7
                If i >= 0 And i <= nbSem - 1 Then charges(i) = charges(i) + 1
            End If
        End If
    Next d
End Sub

Private Function TrigrammeProjet(nom As String) As String
    ' Abréviation d'un nom de projet pour la grille de charge : les 3
    ' premiers caractères du 1er mot, un espace, puis les 3 premiers
    ' caractères du 2e mot (« Projet Alpha » -> « Pro Alp », « Refonte
    ' Site-Web » -> « Ref Sit »). Les mots sont séparés par des espaces
    ' ou des tirets (les deux mélangés sont tolérés : « Projet - Bêta »
    ' donne aussi « Pro Bêt »). Un nom d'un seul mot garde ses 3
    ' premiers caractères, un 3e mot ou plus est ignoré.
    Dim t As String, mots() As String, res As String
    Dim i As Long, n As Long
    t = Replace(Trim$(nom), "-", " ")
    mots = Split(t, " ")
    n = 0
    res = ""
    For i = LBound(mots) To UBound(mots)
        If Len(mots(i)) > 0 Then
            n = n + 1
            If n = 1 Then
                res = Left$(mots(i), 3)
            ElseIf n = 2 Then
                res = res & " " & Left$(mots(i), 3)
                Exit For
            End If
        End If
    Next i
    TrigrammeProjet = res
End Function

Private Function TrigrammesSemaine(prenom As String, d1 As Date, d2 As Date) As String
    ' Abréviations des projets traités par la personne entre d1 et d2 :
    ' TrigrammeProjet de chaque projet ayant au moins une tâche sur la
    ' période (3 premiers caractères des deux premiers mots du nom),
    ' triées par ordre alphabétique, assemblées avec un retour à la
    ' ligne entre chaque abréviation (une ligne par projet dans la case
    ' de la grille de charge)
    Dim lo As ListObject, r As Long
    Dim prj As String, temp As String
    Dim deb As Date, fin As Date
    Dim t() As String, nb As Long
    Dim i As Long, j As Long, k As Long
    Set lo = TableSaisie()
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    nb = 0
    For r = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(Trim$(CStr(lo.DataBodyRange.Cells(r, 2).Value)), prenom, vbTextCompare) = 0 Then
            If IsDate(lo.DataBodyRange.Cells(r, 7).Value) And IsDate(lo.DataBodyRange.Cells(r, 8).Value) Then
                ' Bornes de tâche ramenées au jour entier
                ' (Int supprime l'heure éventuelle)
                deb = Int(CDate(lo.DataBodyRange.Cells(r, 7).Value))
                fin = Int(CDate(lo.DataBodyRange.Cells(r, 8).Value))
                ' La tâche touche-t-elle la période [d1;d2] ?
                If deb <= d2 And fin >= d1 Then
                    prj = Trim$(CStr(lo.DataBodyRange.Cells(r, 3).Value))
                    If Len(prj) > 0 Then
                        ' Projet pas encore dans la liste (comparaison
                        ' sans casse, comme partout dans le module)
                        k = 0
                        For i = 1 To nb
                            If StrComp(t(i), prj, vbTextCompare) = 0 Then k = 1
                        Next i
                        If k = 0 Then
                            nb = nb + 1
                            ReDim Preserve t(1 To nb)
                            t(nb) = prj
                        End If
                    End If
                End If
            End If
        End If
    Next r
    ' Tri alphabétique (tri à bulles : le nombre de projets par
    ' personne et par semaine est très faible)
    For i = 1 To nb - 1
        For j = i + 1 To nb
            If StrComp(t(j), t(i), vbTextCompare) < 0 Then
                temp = t(i): t(i) = t(j): t(j) = temp
            End If
        Next j
    Next i
    ' Assemblage : vbLf est le retour à la ligne dans une cellule
    For i = 1 To nb
        TrigrammesSemaine = TrigrammesSemaine & TrigrammeProjet(t(i))
        If i < nb Then TrigrammesSemaine = TrigrammesSemaine & vbLf
    Next i
End Function

Private Function CoulCharge(charge As Double, dispo As Double, _
                            seuilBas As Double, seuilHaut As Double) As Long
    If dispo <= 0 Then
        CoulCharge = coulIndispo
    ElseIf charge <= 0 Then
        CoulCharge = RGB(255, 255, 255)
    ElseIf charge / dispo < seuilBas Then
        CoulCharge = coulVertClair
    ElseIf charge / dispo <= 1 Then
        CoulCharge = coulVert
    ElseIf charge / dispo <= seuilHaut Then
        CoulCharge = coulOrange
    Else
        CoulCharge = coulRouge
    End If
End Function

Private Sub CompterTaches(prenom As String, ByRef nNC As Long, ByRef nEC As Long, _
                         ByRef nT As Long, ByRef ret As Long)
    Dim lo As ListObject, r As Long
    Dim p As String, et As String, rv As Variant
    nNC = 0: nEC = 0: nT = 0: ret = 0
    Set lo = TableSaisie()
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    For r = 1 To lo.DataBodyRange.Rows.Count
        p = Trim$(CStr(lo.DataBodyRange.Cells(r, 2).Value))
        If StrComp(p, prenom, vbTextCompare) = 0 Then
            et = Trim$(CStr(lo.DataBodyRange.Cells(r, 10).Value))
            If StrComp(et, ETAT_T, vbTextCompare) = 0 Then
                nT = nT + 1
            ElseIf StrComp(et, ETAT_EC, vbTextCompare) = 0 Then
                nEC = nEC + 1
            Else
                nNC = nNC + 1
            End If
            rv = lo.DataBodyRange.Cells(r, 11).Value
            If Not IsEmpty(rv) Then
                If IsNumeric(rv) Then ret = ret + CLng(rv)
            End If
        End If
    Next r
End Sub

Private Function ListeProjets() As Collection
    Dim c As New Collection, lo As ListObject, r As Long, pr As String
    Set lo = TableSaisie()
    If Not lo Is Nothing Then
        If Not lo.DataBodyRange Is Nothing Then
            For r = 1 To lo.DataBodyRange.Rows.Count
                pr = Trim$(CStr(lo.DataBodyRange.Cells(r, 3).Value))
                If Len(pr) > 0 Then
                    On Error Resume Next
                    c.Add pr, pr
                    On Error GoTo 0
                End If
            Next r
        End If
    End If
    Set ListeProjets = c
End Function

'--------------------------------------------------------------------------------
' MISE À JOUR : recalcul des tâches (feuille Saisie)
'--------------------------------------------------------------------------------
Private Sub IntegrerLignesSousTableau()
    ' Intègre au tableau de saisie les lignes tapées juste en dessous.
    ' Excel étend normalement un tableau tout seul quand on saisit dans la
    ' ligne immédiatement inférieure, mais cela peut ne pas se produire
    ' (collage, saisie après un tri, etc.) : on agrandit alors le tableau
    ' pour couvrir ces lignes afin qu'elles soient traitées par le recalcul.
    Dim lo As ListObject, s As Worksheet
    Dim r As Long, nb As Long, vides As Long, derniere As Long
    Set lo = TableSaisie()
    If lo Is Nothing Then Exit Sub
    Set s = lo.Parent
    nb = lo.ListColumns.Count
    vides = 0
    derniere = 0
    ' Balayage d'au plus 200 lignes sous le tableau, en s'arrêtant après
    ' 10 lignes entièrement vides consécutives (pour ne pas absorber des
    ' données sans rapport saisies plus bas dans la feuille)
    For r = lo.Range.Row + lo.Range.Rows.Count _
            To lo.Range.Row + lo.Range.Rows.Count + 200
        If EstLigneVide(s, r, lo.Range.Column, nb) Then
            vides = vides + 1
            If vides >= 10 Then Exit For
        Else
            vides = 0
            derniere = r
        End If
    Next r
    If derniere > 0 Then
        ' Agrandissement du tableau jusqu'à la dernière ligne saisie
        lo.Resize s.Range(lo.Range.Cells(1, 1), _
                          s.Cells(derniere, lo.Range.Column + nb - 1))
    End If
End Sub

Private Function EstLigneVide(s As Worksheet, r As Long, col1 As Long, nb As Long) As Boolean
    ' Vrai si les nb colonnes du tableau, à partir de col1, sont vides sur la ligne r
    Dim c As Long, v As Variant
    For c = col1 To col1 + nb - 1
        v = s.Cells(r, c).Value
        If IsError(v) Then Exit Function           ' cellule en erreur = considérée remplie
        If Not IsEmpty(v) Then
            If Len(Trim$(CStr(v))) > 0 Then Exit Function
        End If
    Next c
    EstLigneVide = True
End Function

Private Sub PartagerCapacite(n As Long, tPrenom() As String, tSimul() As Boolean, _
                             tChaine() As Boolean, tDeb() As Date, tDemarr() As Date, _
                             tReste() As Double, tFin() As Date)
    ' PARTAGE DE LA CAPACITÉ ET CHAÎNAGE : 100 % MAXIMUM PAR PERSONNE
    ' Quand plusieurs tâches d'une même personne se chevauchent, elles se
    ' partagent ses jours disponibles à parts égales : 2 tâches simultanées
    ' avancent à 50 % chacune (donc durent 2 fois plus longtemps), 3 tâches
    ' à 33 % chacune, etc. Une tâche isolée avance à 100 %.
    ' Chaînage : une tâche sans date de début (tChaine) démarre le premier
    ' jour disponible après la fin calculée de la tâche précédente de la
    ' même personne (ordre du tableau). Cette fin est la fin REELLE, après
    ' partage de capacité : si la précédente a été ralentie parce qu'elle
    ' était menée en parallèle d'autres tâches, la suivante est décalée
    ' d'autant.
    ' Principe : une simulation jour par jour, à partir d'aujourd'hui (le
    ' travail restant ne peut pas être fait dans le passé). Chaque jour
    ' disponible de la personne, chaque tâche démarrée et non terminée
    ' consomme 1/k journée, k étant le nombre de tâches actives ce jour-là.
    ' La fin calculée d'une tâche est le jour où son reste à faire atteint
    ' zéro ; ce jour-là, la tâche chaînée suivante reçoit son début.
    Dim dejaVues As New Collection      ' personnes déjà simulées
    Dim idx() As Long, restes() As Double, demarrS() As Date
    Dim i As Long, j As Long, k As Long, nbT As Long
    Dim p As String
    Dim d As Date, total As Double, garde As Long
    Dim fini As Boolean

    For i = 1 To n
        p = tPrenom(i)
        If Len(p) > 0 Then
            ' Chaque personne n'est simulée qu'une seule fois
            On Error Resume Next
            dejaVues.Add p, p
            If Err.Number = 0 Then
                On Error GoTo 0
                ' Rassembler TOUTES les tâches de la personne, dans l'ordre
                ' du tableau : les tâches terminées ne travaillent plus mais
                ' servent de point de départ au chaînage
                nbT = 0
                For j = 1 To n
                    If StrComp(tPrenom(j), p, vbTextCompare) = 0 Then nbT = nbT + 1
                Next j
                If nbT > 0 Then
                    ReDim idx(1 To nbT)
                    ReDim restes(1 To nbT)
                    ReDim demarrS(1 To nbT)
                    k = 0
                    total = 0
                    For j = 1 To n
                        If StrComp(tPrenom(j), p, vbTextCompare) = 0 Then
                            k = k + 1
                            idx(k) = j
                            demarrS(k) = 0       ' 0 = pas encore démarrée
                            If tSimul(j) Then
                                restes(k) = tReste(j)
                                total = total + tReste(j)
                                If Not tChaine(j) Then
                                    ' Début saisi : la tâche démarre à cette date
                                    demarrS(k) = tDemarr(j)
                                ElseIf k = 1 Then
                                    ' Première tâche de la personne sans
                                    ' début : au plus tôt aujourd'hui
                                    demarrS(k) = ProchainJourDispo(p, Date)
                                    tDeb(j) = demarrS(k)
                                ElseIf Not tSimul(idx(k - 1)) Then
                                    ' La tâche précédente est terminée, sa
                                    ' fin est déjà connue : la chaîne démarre
                                    ' juste après
                                    demarrS(k) = ProchainJourDispo(p, tFin(idx(k - 1)) + 1)
                                    tDeb(j) = demarrS(k)
                                End If
                                ' Sinon (précédente à simuler) : le début de
                                ' cette tâche sera fixé le jour où la
                                ' précédente se terminera (voir plus bas)
                            Else
                                restes(k) = 0    ' tâche terminée
                            End If
                        End If
                    Next j
                    ' Simulation jour par jour, à partir d'aujourd'hui (le
                    ' travail restant ne peut pas être fait dans le passé)
                    d = Date
                    garde = 0
                    Do
                        ' Tâches actives ce jour (démarrées, reste à faire)
                        k = 0
                        For j = 1 To nbT
                            If restes(j) > EPS_TRAVAIL Then
                                If demarrS(j) > 0 And demarrS(j) <= d Then k = k + 1
                            End If
                        Next j
                        If k > 0 Then
                            If JourDispo(p, d) Then
                                ' Chaque tâche active consomme 1/k journée
                                For j = 1 To nbT
                                    If restes(j) > EPS_TRAVAIL Then
                                        If demarrS(j) > 0 And demarrS(j) <= d Then
                                            restes(j) = restes(j) - 1# / k
                                            If restes(j) <= EPS_TRAVAIL Then
                                                restes(j) = 0
                                                tFin(idx(j)) = d    ' fin le jour du dernier travail
                                                ' Chaînage : la tâche suivante de la
                                                ' personne (celle sans début saisi)
                                                ' démarre le premier jour disponible
                                                ' après cette fin calculée, décalée
                                                ' par le partage de capacité
                                                If j < nbT Then
                                                    If tSimul(idx(j + 1)) Then
                                                        If tChaine(idx(j + 1)) And demarrS(j + 1) = 0 Then
                                                            demarrS(j + 1) = ProchainJourDispo(p, d + 1)
                                                            tDeb(idx(j + 1)) = demarrS(j + 1)
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                Next j
                            End If
                        End If
                        ' Terminé quand plus aucun reste à faire
                        fini = True
                        For j = 1 To nbT
                            If restes(j) > EPS_TRAVAIL Then fini = False
                        Next j
                        If fini Then Exit Do
                        d = d + 1     ' + 1 = + 1 jour entier (voir "ASTUCE VBA")
                        ' Garde-fou : si la simulation dérape (absences très
                        ' longues...), on s'arrête et les fins individuelles
                        ' (calculées sans chevauchement) restent en place
                        garde = garde + 1
                        If garde > total * 3 + 1100 Then Exit Do
                    Loop
                    ' Sécurité : une tâche chaînée jamais démarrée (garde-fou
                    ' déclenché) repart d'aujourd'hui pour rester affichable
                    For j = 1 To nbT
                        If tSimul(idx(j)) Then
                            If tChaine(idx(j)) And tDeb(idx(j)) = 0 Then
                                tDeb(idx(j)) = ProchainJourDispo(p, Date)
                            End If
                        End If
                    Next j
                End If
            Else
                On Error GoTo 0
            End If
        End If
    Next i
End Sub

Public Sub RecalculerSaisie()
    Dim lo As ListObject, r As Long, num As Long
    Dim prenom As String, etat As String
    Dim duree As Long, retard As Long
    Dim deb As Date, finTh As Date, av As Double
    Dim reste As Double, demarr As Date, incoherent As Boolean
    Dim v As Variant, finPrec As Variant
    Dim ligne As Range

    ' Tableaux de travail : une entrée par ligne du tableau. Le recalcul
    ' se fait en 3 passes : (1) débuts et projections individuelles,
    ' (2) partage de capacité et chaînage des tâches sans début,
    ' (3) écriture.
    Dim n As Long
    Dim tPrenom() As String, tDeb() As Date, tEtat() As String
    Dim tAv() As Double, tDuree() As Long, tFinTh() As Date
    Dim tReste() As Double, tDemarr() As Date, tFin() As Date, tSimul() As Boolean
    Dim tChaine() As Boolean

    ' Lignes saisies juste sous le tableau : intégrées d'abord au tableau
    ' pour être prises en compte par le recalcul
    Call IntegrerLignesSousTableau

    Set lo = TableSaisie()
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    n = lo.DataBodyRange.Rows.Count
    ReDim tPrenom(1 To n): ReDim tDeb(1 To n): ReDim tEtat(1 To n)
    ReDim tAv(1 To n): ReDim tDuree(1 To n): ReDim tFinTh(1 To n)
    ReDim tReste(1 To n): ReDim tDemarr(1 To n): ReDim tFin(1 To n): ReDim tSimul(1 To n): ReDim tChaine(1 To n)

    InitCouleurs
    Application.ScreenUpdating = False

    ' ---- PAS 1 : débuts, restes à faire et projections individuelles
    ' (à 100 % chacune, comme si la tâche était seule)
    Dim finsPrec As New Collection   ' dernière fin projetée par personne
    For r = 1 To n
        ' Remise à zéro du style de la ligne avant recolorage : un état
        ' peut avoir changé depuis le dernier passage
        Set ligne = lo.DataBodyRange.Rows(r)
        ligne.Interior.ColorIndex = xlNone
        ligne.Font.ColorIndex = xlColorIndexAutomatic

        prenom = Trim$(CStr(lo.DataBodyRange.Cells(r, 2).Value))
        tPrenom(r) = prenom
        If Len(prenom) > 0 Then

            ' Renumérotation systématique : chaque tâche reçoit un numéro
            ' séquentiel (1, 2, 3...) dans l'ordre du tableau, même si la
            ' cellule contenait déjà un numéro (doublon, trou laissé par
            ' une suppression ou un tri, numéro saisi à la main...)
            num = num + 1
            lo.DataBodyRange.Cells(r, 1).Value = num

            ' Durée en jours ouvrés
            v = lo.DataBodyRange.Cells(r, 5).Value
            If Not IsEmpty(v) And IsNumeric(v) Then duree = CLng(v) Else duree = 0
            If duree < 0 Then duree = 0

            ' Avancement de 0 à 100
            v = lo.DataBodyRange.Cells(r, 9).Value
            If Not IsEmpty(v) And IsNumeric(v) Then av = CDbl(v) Else av = 0
            If av < 0 Then av = 0
            If av > 100 Then av = 100

            ' État automatique si la cellule est vide
            etat = Trim$(CStr(lo.DataBodyRange.Cells(r, 10).Value))
            If Len(etat) = 0 Then
                If av >= 100 Then
                    etat = ETAT_T
                ElseIf av > 0 Then
                    etat = ETAT_EC
                Else
                    etat = ETAT_NC
                End If
                lo.DataBodyRange.Cells(r, 10).Value = etat
            End If
            tDuree(r) = duree
            tAv(r) = av
            tEtat(r) = etat

            ' Date de début : saisie, ou chaînage automatique. Pour une tâche
            ' encore à faire, le chaînage (début = premier jour disponible
            ' après la fin calculée de la tâche précédente de la même
            ' personne) se fait dans PartagerCapacite, APRÈS le partage de
            ' capacité : la fin de la précédente est décalée par les tâches
            ' menées en parallèle, et c'est cette fin réelle qui repousse le
            ' début de la suivante.
            v = lo.DataBodyRange.Cells(r, 6).Value
            If Not IsEmpty(v) And IsDate(v) Then
                ' Heure éventuelle ignorée : la tâche démarre au jour entier
                deb = Int(CDate(v))
                tChaine(r) = False
            Else
                tChaine(r) = True
                If StrComp(etat, ETAT_T, vbTextCompare) = 0 Or duree <= 0 Then
                    ' Tâche terminée (ou durée nulle) sans début : chaînage
                    ' sur la fin projetée de la précédente, comme avant
                    ' (rien à simuler, la fin théorique suffit)
                    finPrec = Empty
                    On Error Resume Next
                    finPrec = finsPrec(prenom)
                    On Error GoTo 0
                    If IsDate(finPrec) And Not IsEmpty(finPrec) Then
                        ' CDate(finPrec) + 1 : le jour suivant la fin de la
                        ' tâche précédente (+ 1 = + 1 jour entier)
                        deb = ProchainJourDispo(prenom, CDate(finPrec) + 1)
                    Else
                        deb = ProchainJourDispo(prenom, Date)
                    End If
                Else
                    ' Tâche à faire sans début : début fixé par le chaînage
                    ' de PartagerCapacite (0 en attendant)
                    deb = 0
                End If
            End If
            tDeb(r) = deb

            ' Fin théorique = le planning d'origine : début + durée
            ' en jours disponibles, à 100 % (voir FinTache). Pour une tâche
            ' chaînée à faire, elle sera recalculée au moment de l'écriture,
            ' une fois le début effectif connu (pass 3).
            If tChaine(r) And deb = 0 Then
                finTh = FinTache(prenom, ProchainJourDispo(prenom, Date), duree)
            Else
                finTh = FinTache(prenom, deb, duree)
            End If
            tFinTh(r) = finTh

            ' Reste à faire et démarrage de la projection :
            '   - tâche terminée, ou durée nulle : la fin théorique suffit ;
            '   - tâche en cours : reste = durée x (100 - av) %, arrondi au
            '     jour entier supérieur (une journée entamée compte) ;
            '   - tâche non commencée dont le début est dépassé : durée
            '     complète depuis aujourd'hui ;
            '   - tâche pas encore due : durée complète depuis son début.
            If StrComp(etat, ETAT_T, vbTextCompare) = 0 Or duree <= 0 Then
                tFin(r) = finTh
                tReste(r) = 0
                tSimul(r) = False
            Else
                If av <= 0 Then
                    reste = duree
                Else
                    reste = Application.WorksheetFunction.RoundUp(duree * (100# - av) / 100#, 0)
                    If reste < 1 Then reste = 1
                End If
                ' Le reste à faire démarre au plus tôt aujourd'hui
                ' (IIf garde le début prévu s'il est encore dans le futur)
                demarr = IIf(deb > Date, deb, Date)
                tReste(r) = reste
                tDemarr(r) = demarr
                tSimul(r) = True
                ' Projection individuelle, utilisée si la tâche ne
                ' chevauche aucune autre (et comme secours)
                tFin(r) = FinTache(prenom, demarr, CLng(reste))
            End If

            ' Fin projetée de la personne pour la tâche suivante (sert au
            ' chaînage des tâches terminées sans début ; les tâches à faire
            ' sont chaînées par PartagerCapacite sur la fin réelle)
            On Error Resume Next
            finsPrec.Remove prenom
            On Error GoTo 0
            finsPrec.Add tFin(r), prenom
        End If
    Next r

    ' ---- PAS 2 : partage de capacité entre tâches chevauchantes et
    ' chaînage des tâches sans début (2 tâches simultanées = 50 % chacune ;
    ' une tâche enchaînée démarre après la fin calculée de la précédente,
    ' partage de capacité compris)
    Call PartagerCapacite(n, tPrenom, tSimul, tChaine, tDeb, tDemarr, tReste, tFin)

    ' ---- PAS 3 : écriture des résultats, retard et mise en évidence
    For r = 1 To n
        If Len(tPrenom(r)) > 0 Then
            prenom = tPrenom(r)
            etat = tEtat(r)
            av = tAv(r)
            deb = tDeb(r)
            finTh = tFinTh(r)
            ' Tâche chaînée : la fin théorique se recalcule à partir du
            ' début effectif, connu seulement maintenant (le chaînage s'est
            ' fait après le partage de capacité)
            If tChaine(r) And deb > 0 Then
                finTh = FinTache(prenom, deb, tDuree(r))
                tFinTh(r) = finTh
            End If
            Set ligne = lo.DataBodyRange.Rows(r)

            lo.DataBodyRange.Cells(r, 7).Value = deb
            lo.DataBodyRange.Cells(r, 8).Value = tFin(r)

            ' Retard = écart en jours ouvrés (hors week-ends et fériés)
            ' entre la fin calculée et la fin théorique. Le ralentissement
            ' dû au partage de capacité y apparaît naturellement.
            If tFin(r) > finTh Then
                retard = JoursOuvresEntre(finTh + 1, tFin(r))
            Else
                retard = 0
            End If
            lo.DataBodyRange.Cells(r, 11).Value = retard

            ' --- Mise en évidence de la ligne ---
            If StrComp(etat, ETAT_T, vbTextCompare) = 0 Then
                ' Tâche terminée : ligne entière grisée
                ligne.Interior.Color = coulFondTerminee
                ligne.Font.Color = coulTexteTerminee
            ElseIf StrComp(etat, ETAT_EC, vbTextCompare) = 0 Then
                ' Tâche en cours : texte bleu pour la faire ressortir
                ligne.Font.Color = coulTexteEnCours
            End If

            ' Non commencée alors que la date de début est dépassée :
            ' la cellule État passe en orange
            If StrComp(etat, ETAT_NC, vbTextCompare) = 0 And deb < Date Then
                lo.DataBodyRange.Cells(r, 10).Interior.Color = coulFondDebutDepasse
            End If

            ' Contrôle de cohérence état / avancement : rouge sur les
            ' cellules Avancement et État en cas de contradiction
            If StrComp(etat, ETAT_T, vbTextCompare) = 0 Then
                incoherent = (av < 100)              ' terminée mais pas à 100 %
            ElseIf StrComp(etat, ETAT_EC, vbTextCompare) = 0 Then
                incoherent = (av <= 0 Or av >= 100)   ' en cours à 0 % ou 100 %
            Else
                incoherent = (av > 0)                ' non commencée mais avancée
            End If
            If incoherent Then
                With lo.DataBodyRange.Cells(r, 9)
                    .Interior.Color = coulFondIncoherent
                    .Font.Color = coulTexteIncoherent
                End With
                With lo.DataBodyRange.Cells(r, 10)
                    .Interior.Color = coulFondIncoherent
                    .Font.Color = coulTexteIncoherent
                End With
            End If

            ' Prénom inconnu de la feuille Équipe : la tâche ne peut
            ' entrer dans aucune charge (grille Charge ni Résumé).
            ' La cellule Prénom passe en rouge pour le signaler tout
            ' de suite à la saisie.
            If Not MembreConnu(prenom) Then
                With lo.DataBodyRange.Cells(r, 2)
                    .Interior.Color = coulFondIncoherent
                    .Font.Color = coulTexteIncoherent
                End With
            End If
        End If
    Next r
    Application.ScreenUpdating = True
End Sub

'--------------------------------------------------------------------------------
' MISE À JOUR : grille de charge (feuille Charge)
'--------------------------------------------------------------------------------
Public Sub MajCharge()
    Dim sEq As Worksheet, s As Worksheet
    Dim membres As Variant, nM As Long
    Dim debLundi As Date, nbSem As Long
    Dim seuilBas As Double, seuilHaut As Double
    Dim w As Long, col As Long, r As Long, i As Long
    Dim lundi As Date, vendredi As Date
    Dim p As String, txt As String
    Dim dispo As Double, charge As Double, cap As Double
    Dim nc As Double, nf As Double
    Dim totCharge() As Double, totDispo() As Double
    Dim chargesSem() As Double
    Dim rTot As Long, rAbs As Long, rr As Long, rLeg As Long

    Set sEq = FeuilleReq(SH_EQ)
    Set s = FeuilleReq(SH_CHA)
    InitCouleurs
    Call Horizon(debLundi, nbSem, seuilBas, seuilHaut)
    membres = ListeMembres()
    If IsArray(membres) Then nM = UBound(membres) Else nM = 0
    ReDim totCharge(0 To nbSem - 1)
    ReDim totDispo(0 To nbSem - 1)

    Application.ScreenUpdating = False
    s.Cells.Clear

    ' Titre
    s.Range("A1").Value = "CHARGE PAR PERSONNE ET PAR SEMAINE"
    s.Rows(1).RowHeight = 24
    FormatTitre s.Range("A1")

    ' En-têtes des semaines
    s.Range("A2").Value = "Pers. / Semaine"
    s.Range("A3").Value = "Lundi"
    For w = 0 To nbSem - 1
        col = 2 + w
        ' + 7 * w : avance de semaines entières (une Date est un Double,
        ' ajouter 7 revient à ajouter 7 jours, voir "ASTUCE VBA")
        lundi = debLundi + 7 * w
        s.Cells(2, col).Value = "S" & SemaineISO(lundi)
        s.Cells(3, col).Value = lundi
        s.Cells(3, col).NumberFormat = "ddd dd/mm"
        s.Cells(3, col).Font.Size = 8
        s.Cells(2, col).HorizontalAlignment = xlCenter
        s.Cells(3, col).HorizontalAlignment = xlCenter
    Next w
    StyleEntete s.Range(s.Cells(2, 1), s.Cells(3, 1 + nbSem))

    ' Une ligne par personne (les membres marqués « exclu » en colonne C
    ' de la feuille Équipe n'entrent pas dans les statistiques de
    ' charge : leur ligne est simplement absente de la grille)
    r = 4
    For i = 1 To nM
        p = CStr(membres(i))
        If MembreExclu(p) Then GoTo MembreSuivantCharge
        s.Cells(r, 1).Value = p
        s.Cells(r, 1).Font.Bold = True
        cap = Capacite(p)
        ' Charge de chaque semaine en une seule passe pleine plage
        ' (même résultat qu'un appel ChargeSemaine par semaine, mais
        ' le calcul est fait comme pour le tableau PAR PROJET du
        ' Résumé, sur la plage complète de l'horizon)
        Call ChargesParSemaine(p, debLundi, nbSem, chargesSem)
        For w = 0 To nbSem - 1
            ' + 7 * w : avance de semaines entières (+ 7 sur une Date
            ' = + 7 jours, la Date étant un Double, voir "ASTUCE VBA")
            lundi = debLundi + 7 * w
            vendredi = lundi + 4
            dispo = JoursDispoEntre(p, lundi, vendredi)
            If dispo > cap Then dispo = cap
            charge = chargesSem(w)
            totCharge(w) = totCharge(w) + charge
            totDispo(w) = totDispo(w) + dispo
            ' Affichage : abréviations des projets traités cette semaine
            ' (TrigrammeProjet : 3 premiers caractères des deux premiers
            ' mots du nom, une abréviation par ligne si plusieurs projets
            ' se partagent la semaine). La couleur reste le code de
            ' charge, calculée comme avant.
            If dispo > 0 Then
                txt = TrigrammesSemaine(p, lundi, vendredi)
                If Len(txt) > 0 Then
                    s.Cells(r, 2 + w).Value = txt
                    ' WrapText : autorise le retour à la ligne dans la case
                    s.Cells(r, 2 + w).WrapText = True
                    s.Cells(r, 2 + w).Font.Size = 8
                End If
            End If
            s.Cells(r, 2 + w).HorizontalAlignment = xlCenter
            s.Cells(r, 2 + w).VerticalAlignment = xlCenter
            s.Cells(r, 2 + w).Interior.Color = CoulCharge(charge, dispo, seuilBas, seuilHaut)
        Next w
        ' Hauteur de ligne ajustée aux cases à plusieurs abréviations
        s.Rows(r).AutoFit
        r = r + 1
MembreSuivantCharge:
    Next i

    ' Lignes Dispo équipe et TOTAL charge
    s.Cells(r, 1).Value = "Dispo équipe (j)"
    s.Cells(r, 1).Font.Italic = True
    s.Cells(r + 1, 1).Value = "TOTAL charge (j)"
    s.Cells(r + 1, 1).Font.Bold = True
    For w = 0 To nbSem - 1
        s.Cells(r, 2 + w).Value = totDispo(w)
        s.Cells(r, 2 + w).NumberFormat = "0.0"
        s.Cells(r, 2 + w).Font.Italic = True
        s.Cells(r, 2 + w).HorizontalAlignment = xlCenter
        If totCharge(w) > 0 Then
            s.Cells(r + 1, 2 + w).Value = totCharge(w)
        End If
        s.Cells(r + 1, 2 + w).NumberFormat = "0.0"
        s.Cells(r + 1, 2 + w).Font.Bold = True
        s.Cells(r + 1, 2 + w).HorizontalAlignment = xlCenter
        s.Cells(r + 1, 2 + w).Interior.Color = CoulCharge(totCharge(w), totDispo(w), seuilBas, seuilHaut)
    Next w
    rTot = r + 1
    If nM > 0 Then
        Bordures s.Range(s.Cells(4, 1), s.Cells(rTot, 1 + nbSem))
    End If

    ' Grille des absences
    rAbs = rTot + 3
    s.Cells(rAbs, 1).Value = "ABSENCES (C = congé, F = formation : nombre de jours dans la semaine)"
    FormatTitre s.Cells(rAbs, 1)
    s.Cells(rAbs, 1).Font.Size = 11
    s.Cells(rAbs + 1, 1).Value = "Pers. / Semaine"
    s.Cells(rAbs + 2, 1).Value = "Lundi"
    For w = 0 To nbSem - 1
        col = 2 + w
        ' + 7 * w : avance de semaines entières (une Date est un Double,
        ' ajouter 7 revient à ajouter 7 jours, voir "ASTUCE VBA")
        lundi = debLundi + 7 * w
        s.Cells(rAbs + 1, col).Value = "S" & SemaineISO(lundi)
        s.Cells(rAbs + 2, col).Value = lundi
        s.Cells(rAbs + 2, col).NumberFormat = "ddd dd/mm"
        s.Cells(rAbs + 2, col).Font.Size = 8
        s.Cells(rAbs + 1, col).HorizontalAlignment = xlCenter
        s.Cells(rAbs + 2, col).HorizontalAlignment = xlCenter
    Next w
    StyleEntete s.Range(s.Cells(rAbs + 1, 1), s.Cells(rAbs + 2, 1 + nbSem))

    rr = rAbs + 3
    For i = 1 To nM
        p = CStr(membres(i))
        s.Cells(rr, 1).Value = p
        s.Cells(rr, 1).Font.Bold = True
        For w = 0 To nbSem - 1
            ' + 7 * w : avance de semaines entières (+ 7 sur une Date
            ' = + 7 jours, la Date étant un Double, voir "ASTUCE VBA")
            lundi = debLundi + 7 * w
            vendredi = lundi + 4
            nc = JoursAbsence(p, lundi, vendredi, "Congé")
            nf = JoursAbsence(p, lundi, vendredi, "Formation")
            txt = ""
            If nc > 0 Then txt = "C" & Format$(nc, "0")
            If nf > 0 Then
                If Len(txt) > 0 Then txt = txt & " "
                txt = txt & "F" & Format$(nf, "0")
            End If
            s.Cells(rr, 2 + w).HorizontalAlignment = xlCenter
            If Len(txt) > 0 Then
                s.Cells(rr, 2 + w).Value = txt
                If nc > 0 And nf = 0 Then
                    s.Cells(rr, 2 + w).Interior.Color = coulConge
                ElseIf nf > 0 Then
                    s.Cells(rr, 2 + w).Interior.Color = coulFormation
                End If
            End If
        Next w
        rr = rr + 1
    Next i
    If nM > 0 Then
        Bordures s.Range(s.Cells(rAbs + 1, 1), s.Cells(rr - 1, 1 + nbSem))
    End If

    ' Légende
    rLeg = rr + 2
    s.Cells(rLeg, 1).Value = "LÉGENDE"
    FormatTitre s.Cells(rLeg, 1)
    s.Cells(rLeg, 1).Font.Size = 11
    AjouterLegende s, rLeg + 1, coulConge, "Congé (grille des absences)"
    AjouterLegende s, rLeg + 2, coulFormation, "Formation (grille des absences)"
    AjouterLegende s, rLeg + 3, RGB(255, 255, 255), "Blanc : aucune tâche planifiée"
    AjouterLegende s, rLeg + 4, coulIndispo, "Gris : aucun jour disponible (férié, absence)"
    AjouterLegende s, rLeg + 5, RGB(255, 255, 255), "Cases des semaines : abréviations des projets traités (3 premiers caractères des 2 premiers mots, une par ligne)"

    ' Largeurs de colonnes
    s.Columns(1).ColumnWidth = 22
    s.Range(s.Columns(2), s.Columns(1 + nbSem)).ColumnWidth = 7.5

    Application.ScreenUpdating = True
End Sub

Private Sub AjouterLegende(s As Worksheet, r As Long, coul As Long, texte As String)
    s.Cells(r, 2).Interior.Color = coul
    s.Cells(r, 2).Borders.LineStyle = xlContinuous
    s.Cells(r, 3).Value = texte
End Sub

'--------------------------------------------------------------------------------
' MISE À JOUR : résumé numérique (feuille Résumé)
'--------------------------------------------------------------------------------
Public Sub MajResume()
    Dim s As Worksheet
    Dim membres As Variant, nM As Long, i As Long, w As Long, r As Long
    Dim debLundi As Date, nbSem As Long, finGrille As Date
    Dim moisT As Long, finTaux As Date
    Dim seuilBas As Double, seuilHaut As Double
    Dim lo As ListObject
    Dim lundi As Date, p As String, prj As Variant
    Dim ch As Double, dp As Double, tch As Double, tdp As Double
    Dim nNC As Long, nEC As Long, nT As Long, ret As Long
    Dim v As Variant, deb As Date, fin As Date
    Dim a As Date, b As Date, dur As Double, av As Double
    Dim nTot As Long, nNCt As Long, nECt As Long, nTt As Long, nRet As Long
    Dim nP As Long, retP As Long, chP As Double
    Dim dejaP As Collection
    Dim sumD As Double, sumDA As Double
    Dim rD As Long, rF As Long
    Dim sommeCh As Double, sommeDp As Double
    Dim nTachesSaisie As Long, nAvecDates As Long, nTachesHorizon As Long
    Dim nIncoherents As Long
    Dim chargesSem() As Double
    Dim tchSem() As Double, tdpSem() As Double
    Dim minDebT As Date, maxFinT As Date
    Dim txtDiag As String, pT As String
    Dim inconnus As New Collection

    Set s = FeuilleReq(SH_RES)
    InitCouleurs
    Call Horizon(debLundi, nbSem, seuilBas, seuilHaut)
    finGrille = debLundi + 7 * nbSem - 1
    ' Fenêtre du tableau PAR PERSONNE : les X prochains mois (M7 de la
    ' feuille Équipe, 3 par défaut), à partir du lundi de la grille.
    ' DateAdd("m", n, d) avance la date de n mois calendaires.
    moisT = MoisTaux()
    finTaux = DateAdd("m", moisT, debLundi) - 1
    membres = ListeMembres()
    If IsArray(membres) Then nM = UBound(membres) Else nM = 0
    Set lo = TableSaisie()

    ' Scan préalable des tâches pour le diagnostic « charges nulles » :
    ' combien de tâches sont saisies, combien ont des dates calculées,
    ' combien chevauchent la fenêtre du taux (X prochains mois), et les
    ' tâches de cette fenêtre appartiennent-elles toutes à des membres
    ' de l'équipe ?
    nTachesSaisie = 0
    nAvecDates = 0
    nTachesHorizon = 0
    nIncoherents = 0
    minDebT = 0
    maxFinT = 0
    If Not lo Is Nothing Then
        If Not lo.DataBodyRange Is Nothing Then
            For i = 1 To lo.DataBodyRange.Rows.Count
                pT = Trim$(CStr(lo.DataBodyRange.Cells(i, 2).Value))
                If Len(pT) > 0 Then
                    nTachesSaisie = nTachesSaisie + 1
                    If IsDate(lo.DataBodyRange.Cells(i, 7).Value) And IsDate(lo.DataBodyRange.Cells(i, 8).Value) Then
                        nAvecDates = nAvecDates + 1
                        deb = Int(CDate(lo.DataBodyRange.Cells(i, 7).Value))
                        fin = Int(CDate(lo.DataBodyRange.Cells(i, 8).Value))
                        If minDebT = 0 Or deb < minDebT Then minDebT = deb
                        If fin > maxFinT Then maxFinT = fin
                        ' Fin antérieure au début : dates incohérentes,
                        ' la tâche ne peut couvrir aucune journée
                        If deb > fin Then nIncoherents = nIncoherents + 1
                        ' La tâche chevauche-t-elle la fenêtre du taux
                        ' (les X prochains mois du PAR PERSONNE) ?
                        If deb <= finTaux And fin >= debLundi Then
                            nTachesHorizon = nTachesHorizon + 1
                            ' Prénom inconnu de l'équipe : la tâche ne peut
                            ' compter dans la charge d'aucune personne
                            If Not MembreConnu(pT) Then
                                On Error Resume Next
                                inconnus.Add pT, pT    ' doublon ignoré
                                On Error GoTo 0
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If

    Application.ScreenUpdating = False
    s.Cells.Clear
    s.Range("A1").Value = "RÉSUMÉ NUMÉRIQUE DE LA CHARGE"
    s.Rows(1).RowHeight = 24
    FormatTitre s.Range("A1")

    ' ------------------------------------------------ PAR PERSONNE
    r = 3
    s.Cells(r, 1).Value = "PAR PERSONNE (charge, disponibilité et taux sur les " _
                          & moisT & " prochains mois)"
    FormatTitre s.Cells(r, 1)
    s.Cells(r, 1).Font.Size = 11
    r = r + 1
    EcrireLigne s, r, Array("Prénom", "Charge planifiée (j)", "Disponible (j)", "Taux de charge", _
                            "Non commencées", "En cours", "Terminées", "Retard cumulé (j)")
    StyleEntete s.Range(s.Cells(r, 1), s.Cells(r, 8))
    r = r + 1
    rD = r
    For i = 1 To nM
        p = CStr(membres(i))
        ' Membre exclu (« exclu » en colonne C de la feuille Équipe) :
        ' pas de ligne dans les statistiques de charge
        If MembreExclu(p) Then GoTo MembreSuivantResume
        ch = 0
        dp = 0
        ' Charge sur la FENÊTRE des X prochains mois (de debLundi à
        ' finTaux) : même principe que l'appel pleine plage qui
        ' alimente le tableau PAR PROJET (filtre projet en moins).
        ch = ChargeSemaine(p, debLundi, finTaux)
        For w = 0 To nbSem - 1
            ' + 7 * w : avance de semaines entières (+ 7 sur une Date
            ' = + 7 jours, la Date étant un Double, voir "ASTUCE VBA")
            lundi = debLundi + 7 * w
            If lundi > finTaux Then Exit For
            ' MinD sur des nombres cette fois (et non des dates) : la
            ' disponibilité de la semaine est plafonnée à la capacité,
            ' d'où le type Double des paramètres de MinD/MaxD. La
            ' dernière semaine est tronquée à finTaux.
            dp = dp + MinD(JoursDispoEntre(p, lundi, MinD(lundi + 4, finTaux)), Capacite(p))
        Next w
        sommeCh = sommeCh + ch
        sommeDp = sommeDp + dp
        Call CompterTaches(p, nNC, nEC, nT, ret)
        s.Cells(r, 1).Value = p
        s.Cells(r, 2).Value = ch
        s.Cells(r, 3).Value = dp
        If dp > 0 Then
            s.Cells(r, 4).Value = ch / dp
            s.Cells(r, 4).Interior.Color = CoulCharge(ch, dp, seuilBas, seuilHaut)
        Else
            s.Cells(r, 4).Value = 0
        End If
        s.Cells(r, 5).Value = nNC
        s.Cells(r, 6).Value = nEC
        s.Cells(r, 7).Value = nT
        s.Cells(r, 8).Value = ret
        r = r + 1
MembreSuivantResume:
    Next i
    rF = r - 1
    If rF >= rD Then
        s.Range(s.Cells(rD, 2), s.Cells(rF, 3)).NumberFormat = "0.0"
        s.Range(s.Cells(rD, 4), s.Cells(rF, 4)).NumberFormat = "0%"
        s.Range(s.Cells(rD, 5), s.Cells(rF, 8)).NumberFormat = "0"
        s.Range(s.Cells(rD, 4), s.Cells(rF, 4)).HorizontalAlignment = xlCenter
        Bordures s.Range(s.Cells(rD - 1, 1), s.Cells(rF, 8))
    End If

    ' Diagnostic : toutes les charges nulles alors que des tâches sont
    ' saisies ? La cause EXACTE est affichée en rouge pour dépanner
    ' (le calcul est identique à celui de la grille Charge : la même
    ' fonction ChargeSemaine est utilisée des deux côtés).
    If nM > 0 And nTachesSaisie > 0 And sommeCh <= 0 Then
        If nAvecDates = 0 Then
            txtDiag = "Charge nulle : les colonnes « Début effectif » et « Fin calculée » de la feuille Saisie sont vides ou ne contiennent pas de dates. Lancez MajTout pour recalculer le planning."
        ElseIf nIncoherents > 0 Then
            txtDiag = "Charge nulle : " & nIncoherents & " tâche(s) ont une « Fin calculée » antérieure à leur « Début effectif » (dates incohérentes). Vérifiez les durées, avancements et états dans Saisie, puis relancez MajTout."
        ElseIf nTachesHorizon = 0 Then
            txtDiag = "Charge nulle : aucune tâche ne chevauche la fenêtre des " & moisT & " prochains mois (du " & Format$(debLundi, "dd/mm/yyyy") & " au " & Format$(finTaux, "dd/mm/yyyy") & "), les tâches vont du " & Format$(minDebT, "dd/mm/yyyy") & " au " & Format$(maxFinT, "dd/mm/yyyy") & ". Augmentez le paramètre « Mois du taux PAR PERSONNE » (cellule M7 de la feuille Équipe) ou avancez les dates des tâches (Saisie)."
        ElseIf inconnus.Count > 0 Then
            txtDiag = "Charge nulle : les tâches planifiées dans l'horizon appartiennent à des prénoms absents de la feuille Équipe :"
            For w = 1 To inconnus.Count
                If w > 6 Then Exit For
                txtDiag = txtDiag & " «" & inconnus(w) & "»"
                If w < inconnus.Count And w < 6 Then txtDiag = txtDiag & ","
            Next w
            txtDiag = txtDiag & ". Ajoutez ces personnes dans la feuille Équipe ou corrigez les prénoms dans Saisie (les prénoms inconnus y sont signalés en rouge)."
        ElseIf sommeDp <= 0 Then
            txtDiag = "Charge nulle : aucun membre n'a de jour disponible sur l'horizon. Vérifiez les absences de la feuille Équipe (des dates de congé trop larges rendent une personne indisponible)."
        Else
            txtDiag = "Charge nulle : aucune journée disponible n'est couverte par une tâche. Fenêtre des " & moisT & " prochains mois : du " & Format$(debLundi, "dd/mm/yyyy") & " au " & Format$(finTaux, "dd/mm/yyyy") & ", tâches du " & Format$(minDebT, "dd/mm/yyyy") & " au " & Format$(maxFinT, "dd/mm/yyyy") & ", jours disponibles comptés : " & sommeDp & ". Vérifiez les dates des tâches (Saisie) et les absences (feuille Équipe)."
        End If
        s.Cells(r, 1).Value = txtDiag
        s.Cells(r, 1).Font.Color = RGB(192, 0, 0)
        s.Cells(r, 1).Font.Bold = True
        r = r + 1
    End If

    ' ------------------------------------------------ PAR PROJET
    r = r + 1
    s.Cells(r, 1).Value = "PAR PROJET (charge sur l'horizon, avancement pondéré par la durée)"
    FormatTitre s.Cells(r, 1)
    s.Cells(r, 1).Font.Size = 11
    r = r + 1
    EcrireLigne s, r, Array("Projet", "Charge planifiée (j)", "Avancement moyen", "Nb tâches", "Tâches en retard")
    StyleEntete s.Range(s.Cells(r, 1), s.Cells(r, 5))
    r = r + 1
    rD = r
    If Not lo Is Nothing Then
        If Not lo.DataBodyRange Is Nothing Then
            For Each prj In ListeProjets()
                chP = 0
                sumD = 0
                sumDA = 0
                nP = 0
                retP = 0
                Set dejaP = New Collection
                For i = 1 To lo.DataBodyRange.Rows.Count
                    If StrComp(Trim$(CStr(lo.DataBodyRange.Cells(i, 3).Value)), CStr(prj), vbTextCompare) = 0 Then
                        nP = nP + 1
                        p = Trim$(CStr(lo.DataBodyRange.Cells(i, 2).Value))
                        ' Charge du binôme (personne, projet), comptée une
                        ' seule fois par personne : chaque jour couvert ne
                        ' compte qu'une fois même si plusieurs tâches de la
                        ' personne se chevauchent (partage de capacité,
                        ' 100 % maximum par personne)
                        On Error Resume Next
                        dejaP.Add p, p
                        If Err.Number = 0 Then
                            On Error GoTo 0
                            ' Un membre exclu (« exclu » en colonne C de la
                            ' feuille Équipe) n'entre pas dans la charge
                            ' du projet, ses tâches restent planifiées
                            If Not MembreExclu(p) Then
                                chP = chP + ChargeSemaine(p, debLundi, finGrille, prj)
                            End If
                        Else
                            On Error GoTo 0
                        End If
                        v = lo.DataBodyRange.Cells(i, 5).Value
                        If Not IsEmpty(v) And IsNumeric(v) Then dur = CDbl(v) Else dur = 0
                        v = lo.DataBodyRange.Cells(i, 9).Value
                        If Not IsEmpty(v) And IsNumeric(v) Then av = CDbl(v) Else av = 0
                        If av < 0 Then av = 0
                        If av > 100 Then av = 100
                        sumD = sumD + dur
                        sumDA = sumDA + dur * av
                        v = lo.DataBodyRange.Cells(i, 11).Value
                        If Not IsEmpty(v) And IsNumeric(v) Then
                            If CLng(v) > 0 Then retP = retP + 1
                        End If
                    End If
                Next i
                s.Cells(r, 1).Value = CStr(prj)
                s.Cells(r, 2).Value = chP
                If sumD > 0 Then
                    s.Cells(r, 3).Value = sumDA / sumD / 100
                Else
                    s.Cells(r, 3).Value = 0
                End If
                s.Cells(r, 4).Value = nP
                s.Cells(r, 5).Value = retP
                r = r + 1
            Next prj
        End If
    End If
    rF = r - 1
    If rF >= rD Then
        s.Range(s.Cells(rD, 2), s.Cells(rF, 2)).NumberFormat = "0.0"
        s.Range(s.Cells(rD, 3), s.Cells(rF, 3)).NumberFormat = "0%"
        s.Range(s.Cells(rD, 4), s.Cells(rF, 5)).NumberFormat = "0"
        s.Range(s.Cells(rD, 3), s.Cells(rF, 3)).HorizontalAlignment = xlCenter
        Bordures s.Range(s.Cells(rD - 1, 1), s.Cells(rF, 5))
    End If

    ' ------------------------------------------------ PAR SEMAINE
    r = r + 1
    s.Cells(r, 1).Value = "PAR SEMAINE (équipe complète)"
    FormatTitre s.Cells(r, 1)
    s.Cells(r, 1).Font.Size = 11
    r = r + 1
    EcrireLigne s, r, Array("Semaine", "Lundi", "Charge équipe (j)", "Dispo équipe (j)", "Taux")
    StyleEntete s.Range(s.Cells(r, 1), s.Cells(r, 5))
    r = r + 1
    rD = r
    ' Charges et disponibilités par semaine précalculées : une passe
    ' pleine plage par personne (même calcul que PAR PERSONNE et PAR
    ' PROJET), puis accumulation dans les tableaux tchSem/tdpSem
    ReDim tchSem(0 To nbSem - 1)
    ReDim tdpSem(0 To nbSem - 1)
    For i = 1 To nM
        p = CStr(membres(i))
        ' Membre exclu : ses charges et disponibilités n'entrent pas
        ' dans les totaux de l'équipe
        If MembreExclu(p) Then GoTo MembreSuivantSemaine
        Call ChargesParSemaine(p, debLundi, nbSem, chargesSem)
        For w = 0 To nbSem - 1
            lundi = debLundi + 7 * w
            tchSem(w) = tchSem(w) + chargesSem(w)
            ' MinD sur des nombres (plafonnement à la capacité), même
            ' astuce que dans la feuille Charge.
            tdpSem(w) = tdpSem(w) + MinD(JoursDispoEntre(p, lundi, lundi + 4), Capacite(p))
        Next w
MembreSuivantSemaine:
    Next i
    For w = 0 To nbSem - 1
        ' + 7 * w : avance de semaines entières (une Date est un Double,
        ' ajouter 7 revient à ajouter 7 jours, voir "ASTUCE VBA")
        lundi = debLundi + 7 * w
        tch = tchSem(w)
        tdp = tdpSem(w)
        s.Cells(r, 1).Value = "S" & SemaineISO(lundi)
        s.Cells(r, 2).Value = lundi
        s.Cells(r, 2).NumberFormat = "dd/mm/yyyy"
        s.Cells(r, 3).Value = tch
        s.Cells(r, 4).Value = tdp
        If tdp > 0 Then
            s.Cells(r, 5).Value = tch / tdp
            s.Cells(r, 5).Interior.Color = CoulCharge(tch, tdp, seuilBas, seuilHaut)
        Else
            s.Cells(r, 5).Value = 0
            s.Cells(r, 5).Interior.Color = coulIndispo
        End If
        s.Cells(r, 3).NumberFormat = "0.0"
        s.Cells(r, 4).NumberFormat = "0.0"
        s.Cells(r, 5).NumberFormat = "0%"
        s.Cells(r, 5).HorizontalAlignment = xlCenter
        r = r + 1
    Next w
    rF = r - 1
    If rF >= rD Then
        Bordures s.Range(s.Cells(rD - 1, 1), s.Cells(rF, 5))
    End If

    ' ------------------------------------------------ TÂCHES
    r = r + 1
    s.Cells(r, 1).Value = "TÂCHES"
    FormatTitre s.Cells(r, 1)
    s.Cells(r, 1).Font.Size = 11
    r = r + 1
    EcrireLigne s, r, Array("Indicateur", "Valeur")
    StyleEntete s.Range(s.Cells(r, 1), s.Cells(r, 2))
    r = r + 1
    nTot = 0
    nNCt = 0
    nECt = 0
    nTt = 0
    nRet = 0
    If Not lo Is Nothing Then
        If Not lo.DataBodyRange Is Nothing Then
            For i = 1 To lo.DataBodyRange.Rows.Count
                If Len(Trim$(CStr(lo.DataBodyRange.Cells(i, 2).Value))) > 0 Then
                    nTot = nTot + 1
                    p = Trim$(CStr(lo.DataBodyRange.Cells(i, 10).Value))
                    If StrComp(p, ETAT_T, vbTextCompare) = 0 Then
                        nTt = nTt + 1
                    ElseIf StrComp(p, ETAT_EC, vbTextCompare) = 0 Then
                        nECt = nECt + 1
                    Else
                        nNCt = nNCt + 1
                    End If
                    v = lo.DataBodyRange.Cells(i, 11).Value
                    If Not IsEmpty(v) And IsNumeric(v) Then
                        If CLng(v) > 0 Then nRet = nRet + 1
                    End If
                End If
            Next i
        End If
    End If
    EcrireLigne s, r, Array("Nombre total de tâches", nTot): r = r + 1
    EcrireLigne s, r, Array("Non commencées", nNCt): r = r + 1
    EcrireLigne s, r, Array("En cours", nECt): r = r + 1
    EcrireLigne s, r, Array("Terminées", nTt): r = r + 1
    EcrireLigne s, r, Array("Tâches en retard", nRet): r = r + 1
    s.Range(s.Cells(r - 5, 2), s.Cells(r - 1, 2)).NumberFormat = "0"
    s.Range(s.Cells(r - 6, 1), s.Cells(r - 1, 2)).Borders.LineStyle = xlContinuous
    If nRet > 0 Then
        s.Cells(r - 1, 1).Font.Bold = True
        s.Cells(r - 1, 2).Font.Bold = True
        s.Cells(r - 1, 2).Font.Color = RGB(192, 0, 0)
    End If

    ' Largeurs
    s.Columns(1).ColumnWidth = 26
    s.Range(s.Columns(2), s.Columns(8)).ColumnWidth = 15

    Application.ScreenUpdating = True
End Sub

'--------------------------------------------------------------------------------
' MISE À JOUR GLOBALE
'--------------------------------------------------------------------------------
Public Sub MajTout()
    Dim noms As Variant, i As Long
    noms = Array(SH_SAI, SH_CHA, SH_RES, SH_EQ, SH_FER)
    For i = LBound(noms) To UBound(noms)
        If Feuille(CStr(noms(i))) Is Nothing Then
            MsgBox "La feuille '" & noms(i) & "' est absente." & vbCrLf & _
                   "Exécutez d'abord la macro ConstruireClasseur.", vbExclamation
            Exit Sub
        End If
    Next i

    Application.ScreenUpdating = False
    On Error GoTo Erreur
    RecalculerSaisie
    MajCharge
    MajResume
    Application.ScreenUpdating = True
    Exit Sub
Erreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur pendant la mise à jour : " & Err.Description, vbExclamation
End Sub

'--------------------------------------------------------------------------------
' JOURS FÉRIÉS FRANÇAIS (calcul automatique de Pâques, Ascension, Pentecôte)
'--------------------------------------------------------------------------------
Private Function DimanchePaques(an As Long) As Date
    Dim a As Long, b As Long, c As Long, d As Long, e As Long
    Dim f As Long, g As Long, h As Long, i As Long, k As Long
    Dim l As Long, m As Long, mois As Long, jour As Long
    a = an Mod 19
    b = an \ 100
    c = an Mod 100
    d = b \ 4
    e = b Mod 4
    f = (b + 8) \ 25
    g = (b - f + 1) \ 3
    h = (19 * a + b - d - g + 15) Mod 30
    i = c \ 4
    k = c Mod 4
    l = (32 + 2 * e + 2 * i - h - k) Mod 7
    m = (a + 11 * h + 22 * l) \ 451
    mois = (h + l - 7 * m + 114) \ 31
    jour = ((h + l - 7 * m + 114) Mod 31) + 1
    DimanchePaques = DateSerial(an, mois, jour)
End Function

Private Sub AjouterFerie(s As Worksheet, ByRef ligne As Long, d As Date, libelle As String)
    s.Cells(ligne, 1).Value = d
    s.Cells(ligne, 2).Value = libelle
    ligne = ligne + 1
End Sub

Private Sub RemplirFeries(s As Worksheet, an As Long, ByRef ligne As Long)
    Dim paques As Date
    paques = DimanchePaques(an)
    AjouterFerie s, ligne, DateSerial(an, 1, 1), "Jour de l'an"
    AjouterFerie s, ligne, paques + 1, "Lundi de Pâques"
    AjouterFerie s, ligne, DateSerial(an, 5, 1), "Fête du travail"
    AjouterFerie s, ligne, DateSerial(an, 5, 8), "Victoire 1945"
    AjouterFerie s, ligne, paques + 39, "Ascension"
    AjouterFerie s, ligne, paques + 50, "Lundi de Pentecôte"
    AjouterFerie s, ligne, DateSerial(an, 7, 14), "Fête nationale"
    AjouterFerie s, ligne, DateSerial(an, 8, 15), "Assomption"
    AjouterFerie s, ligne, DateSerial(an, 11, 1), "Toussaint"
    AjouterFerie s, ligne, DateSerial(an, 11, 11), "Armistice"
    AjouterFerie s, ligne, DateSerial(an, 12, 25), "Noël"
End Sub

Public Sub AjouterFeriesAnnee()
    Dim rep As String, an As Long, s As Worksheet, ligne As Long
    rep = InputBox("Année des jours fériés à ajouter (par exemple 2028) :", "Jours fériés")
    If Len(Trim$(rep)) = 0 Then Exit Sub
    If Not IsNumeric(rep) Then
        MsgBox "Année invalide.", vbExclamation
        Exit Sub
    End If
    an = CLng(Val(rep))
    Set s = FeuilleReq(SH_FER)
    ligne = s.Cells(s.Rows.Count, 1).End(xlUp).Row + 1
    RemplirFeries s, an, ligne
    MsgBox "Jours fériés de " & an & " ajoutés à la feuille 'Jours Fériés'.", vbInformation
End Sub

'--------------------------------------------------------------------------------
' MISE EN FORME : petites procédures partagées
'--------------------------------------------------------------------------------
Private Sub FormatTitre(c As Range)
    c.Font.Bold = True
    c.Font.Size = 14
    c.Font.Color = RGB(31, 78, 120)
End Sub

Private Sub StyleEntete(rng As Range)
    rng.Font.Bold = True
    rng.Interior.Color = RGB(68, 114, 196)
    rng.Font.Color = RGB(255, 255, 255)
    rng.HorizontalAlignment = xlCenter
End Sub

Private Sub Bordures(rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(166, 166, 166)
    End With
End Sub

Private Sub EcrireLigne(s As Worksheet, r As Long, valeurs As Variant, Optional col As Long = 1)
    Dim i As Long
    For i = LBound(valeurs) To UBound(valeurs)
        s.Cells(r, col + i - LBound(valeurs)).Value = valeurs(i)
    Next i
End Sub

'--------------------------------------------------------------------------------
' CONSTRUCTION DU CLASSEUR
'--------------------------------------------------------------------------------
Public Sub ConstruireClasseur()
    Dim reponse As VbMsgBoxResult
    reponse = MsgBox("Cette macro construit (ou reconstruit) les 5 feuilles du planning :" & vbCrLf & _
                     "Saisie, Charge, Résumé, Équipe, Jours Fériés." & vbCrLf & vbCrLf & _
                     "Les données des anciennes versions de ces feuilles seront effacées." & vbCrLf & _
                     "Continuer ?", vbYesNo + vbQuestion, "Construction du classeur")
    If reponse <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    On Error GoTo Erreur

    Dim s As Worksheet, lo As ListObject, lr As ListRow, btn As Button
    Dim ligne As Long, i As Long

    ' ============================ FEUILLE ÉQUIPE ============================
    Set s = FeuilleNeuve(SH_EQ, RGB(128, 128, 128))
    s.Range("A1").Value = "MEMBRES DE L'ÉQUIPE"
    FormatTitre s.Range("A1")
    EcrireLigne s, 2, Array("Prénom", "Capacité (j/sem)", "Rôle / Notes (« exclu » = hors stats)")
    StyleEntete s.Range("A2:C2")
    s.Range("A3").Value = "Alice": s.Range("B3").Value = 5
    s.Range("A4").Value = "Bruno": s.Range("B4").Value = 5
    s.Range("A5").Value = "Chloé": s.Range("B5").Value = 4: s.Range("C5").Value = "Temps partiel (4 j/sem)"
    s.Range("A6").Value = "David": s.Range("B6").Value = 5
    Bordures s.Range("A2:C6")

    s.Range("F1").Value = "ABSENCES (congés, formations...)"
    FormatTitre s.Range("F1")
    EcrireLigne s, 2, Array("Prénom", "Type", "Début", "Fin", "Commentaire"), 6
    StyleEntete s.Range("F2:J2")
    s.Range("F3").Value = "Alice": s.Range("G3").Value = "Congé"
    s.Range("H3").Value = DateSerial(2026, 12, 21): s.Range("I3").Value = DateSerial(2027, 1, 1)
    s.Range("J3").Value = "Congés de fin d'année"
    s.Range("F4").Value = "Bruno": s.Range("G4").Value = "Formation"
    s.Range("H4").Value = DateSerial(2026, 11, 16): s.Range("I4").Value = DateSerial(2026, 11, 17)
    s.Range("J4").Value = "Formation sécurité"
    s.Range("H3:I500").NumberFormat = "dd/mm/yyyy"
    Bordures s.Range("F2:J4")

    s.Range("L1").Value = "PARAMÈTRES"
    FormatTitre s.Range("L1")
    s.Range("L2").Value = "Début de la grille (lundi, vide = auto)"
    s.Range("L3").Value = "Nombre de semaines"
    s.Range("L4").Value = "Seuil sous-charge (%)"
    s.Range("L5").Value = "Seuil surcharge (%)"
    s.Range("L6").Value = "Capacité par défaut (j/sem)"
    s.Range("L7").Value = "Mois du taux PAR PERSONNE"
    s.Range("M3").Value = 26
    s.Range("M4").Value = 80
    s.Range("M5").Value = 120
    s.Range("M6").Value = 5
    s.Range("M7").Value = 3
    s.Range("L2:L7").Font.Bold = True
    Bordures s.Range("L1:M7")

    s.Columns(1).ColumnWidth = 14
    s.Columns(2).ColumnWidth = 15
    s.Columns(3).ColumnWidth = 24
    s.Columns(6).ColumnWidth = 12
    s.Columns(7).ColumnWidth = 12
    s.Columns(8).ColumnWidth = 12
    s.Columns(9).ColumnWidth = 12
    s.Columns(10).ColumnWidth = 24
    s.Columns(12).ColumnWidth = 36
    s.Columns(13).ColumnWidth = 10

    ' Nom dynamique pour la liste des membres : créé AVANT les validations qui
    ' l'utilisent, sinon erreur "ListeEquipe n'est pas défini" à l'exécution
    ThisWorkbook.Names.Add Name:="ListeEquipe", RefersTo:="='" & SH_EQ & "'!$A$3:$A$200"

    ' Validations de la feuille Équipe
    With s.Range("F3:F500").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=ListeEquipe"
    End With
    With s.Range("G3:G500").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="Congé,Formation,Autre"
    End With

    ' ============================ FEUILLE JOURS FÉRIÉS ============================
    Set s = FeuilleNeuve(SH_FER, RGB(128, 128, 128))
    s.Range("A1").Value = "JOURS FÉRIÉS (France)"
    FormatTitre s.Range("A1")
    EcrireLigne s, 2, Array("Date", "Libellé")
    StyleEntete s.Range("A2:B2")
    ligne = 3
    RemplirFeries s, 2026, ligne
    RemplirFeries s, 2027, ligne
    s.Range(s.Cells(3, 1), s.Cells(ligne - 1, 1)).NumberFormat = "dd/mm/yyyy"
    s.Range("D2").Value = "Ajoutez ici vos jours exceptionnels (ponts, fermeture d'entreprise...), puis relancez la mise à jour."
    s.Range("D2").Font.Italic = True
    s.Range("D2").Font.Color = RGB(120, 120, 120)
    s.Columns(1).ColumnWidth = 12
    s.Columns(2).ColumnWidth = 22
    Bordures s.Range(s.Cells(2, 1), s.Cells(ligne - 1, 2))

    ' ============================ FEUILLE SAISIE ============================
    Set s = FeuilleNeuve(SH_SAI, RGB(0, 153, 0))
    s.Range("A1").Value = "SAISIE DES TÂCHES"
    s.Rows(1).RowHeight = 24
    FormatTitre s.Range("A1")
    EcrireLigne s, 2, Array("N°", "Prénom", "Projet", "Description", "Durée (j ouvrés)", _
                            "Début (vide = auto)", "Début effectif", "Fin calculée", _
                            "Avancement (%)", "État", "Retard (j)", "Notes")
    Set lo = s.ListObjects.Add(xlSrcRange, s.Range("A2:L2"), , xlYes)
    lo.Name = "TblSaisie"
    On Error Resume Next
    lo.TableStyle = "TableStyleMedium9"
    On Error GoTo Erreur
    StyleEntete s.Range("A2:L2")
    ' Bleu terne sur les en-têtes des colonnes calculées automatiquement
    ' (Début effectif, Fin calculée, Retard) : elles se distinguent des
    ' colonnes saisies sans crier sur la feuille
    s.Range("G2").Interior.Color = RGB(158, 174, 204)
    s.Range("H2").Interior.Color = RGB(158, 174, 204)
    s.Range("K2").Interior.Color = RGB(158, 174, 204)

    ' Exemples de tâches (remplaçables par vos données)
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(1, "Alice", "Projet Alpha", "Cadrage et spécifications", 5, _
                           DateSerial(2026, 11, 9), Empty, Empty, 40, ETAT_EC, Empty, "")
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(2, "Alice", "Projet Alpha", "Développement module A", 8, _
                           Empty, Empty, Empty, 0, Empty, Empty, "Début vide : s'enchaîne sur la tâche n°1")
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(3, "Bruno", "Projet Bêta", "Audit sécurité", 3, _
                           DateSerial(2026, 11, 11), Empty, Empty, 60, ETAT_EC, Empty, "Le 11/11 (férié) est sauté")
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(4, "Chloé", "Projet Alpha", "Recette fonctionnelle", 6, _
                           Empty, Empty, Empty, 0, Empty, Empty, "")
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(5, "David", "Projet Gamma", "Rédaction documentation", 2, _
                           DateSerial(2026, 10, 26), Empty, Empty, 100, ETAT_T, Empty, "")
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(6, "Chloé", "Projet Bêta", "Refonte de la page d'accueil", 4, _
                           Empty, Empty, Empty, 10, ETAT_EC, Empty, "")

    ' Formats de colonnes
    s.Range("F3:G1000").NumberFormat = "dd/mm/yyyy"
    s.Range("H3:H1000").NumberFormat = "dd/mm/yyyy"
    s.Range("I3:I1000").NumberFormat = "0"" %"""
    s.Range("K3:K1000").NumberFormat = "0"
    s.Range("D3:D1000").WrapText = True
    s.Columns(1).ColumnWidth = 5
    s.Columns(2).ColumnWidth = 12
    s.Columns(3).ColumnWidth = 16
    s.Columns(4).ColumnWidth = 42
    s.Columns(5).ColumnWidth = 9
    s.Columns(6).ColumnWidth = 12
    s.Columns(7).ColumnWidth = 12
    s.Columns(8).ColumnWidth = 12
    s.Columns(9).ColumnWidth = 12
    s.Columns(10).ColumnWidth = 15
    s.Columns(11).ColumnWidth = 9
    s.Columns(12).ColumnWidth = 36

    ' Validations de saisie
    With s.Range("B3:B1000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=ListeEquipe"
    End With
    With s.Range("E3:E1000").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertWarning, _
             Operator:=xlBetween, Formula1:="0", Formula2:="1000"
    End With
    With s.Range("I3:I1000").Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="0", Formula2:="100"
    End With
    With s.Range("J3:J1000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:=ETAT_NC & "," & ETAT_EC & "," & ETAT_T
    End With

    ' Mises en forme conditionnelles (État et Retard)
    s.Range("J3:J1000").FormatConditions.Delete
    With s.Range("J3:J1000").FormatConditions.Add(xlCellValue, xlEqual, """" & ETAT_T & """")
        .Interior.Color = RGB(198, 239, 206)
    End With
    With s.Range("J3:J1000").FormatConditions.Add(xlCellValue, xlEqual, """" & ETAT_EC & """")
        .Interior.Color = RGB(189, 215, 238)
    End With
    With s.Range("J3:J1000").FormatConditions.Add(xlCellValue, xlEqual, """" & ETAT_NC & """")
        .Interior.Color = RGB(217, 217, 217)
    End With
    s.Range("K3:K1000").FormatConditions.Delete
    With s.Range("K3:K1000").FormatConditions.Add(xlCellValue, xlGreater, "0")
        .Font.Bold = True
        .Font.Color = RGB(192, 0, 0)
        .Interior.Color = RGB(255, 199, 206)
    End With

    ' Aide contextuelle sur les en-têtes
    s.Range("F2").ClearComments
    s.Range("F2").AddComment "Laissez vide pour enchaîner automatiquement après la fin de la tâche précédente de la même personne (ordre du tableau)."
    s.Range("G2").ClearComments
    s.Range("G2").AddComment "Calculé automatiquement (date retenue après jours fériés et absences)."
    s.Range("H2").ClearComments
    s.Range("H2").AddComment "Calculée automatiquement : durée en jours disponibles."
    s.Range("K2").ClearComments
    s.Range("K2").AddComment "Calculé : jours ouvrés entre la fin calculée et aujourd'hui si la tâche n'est pas terminée."

    ' Bouton de mise à jour
    Set btn = s.Buttons.Add(200, 2, 190, 20)
    btn.Caption = "Mettre à jour le planning"
    btn.OnAction = "MajTout"
    btn.Font.Size = 10
    btn.Font.Bold = True

    ' ============================ FEUILLE CHARGE ============================
    Set s = FeuilleNeuve(SH_CHA, RGB(0, 102, 204))
    s.Range("A1").Value = "CHARGE PAR PERSONNE ET PAR SEMAINE"
    s.Rows(1).RowHeight = 24
    FormatTitre s.Range("A1")
    Set btn = s.Buttons.Add(330, 2, 150, 20)
    btn.Caption = "Mettre à jour"
    btn.OnAction = "MajTout"
    btn.Font.Size = 10
    btn.Font.Bold = True

    ' ============================ FEUILLE RÉSUMÉ ============================
    Set s = FeuilleNeuve(SH_RES, RGB(237, 125, 49))
    s.Range("A1").Value = "RÉSUMÉ NUMÉRIQUE DE LA CHARGE"
    s.Rows(1).RowHeight = 24
    FormatTitre s.Range("A1")
    Set btn = s.Buttons.Add(330, 2, 150, 20)
    btn.Caption = "Mettre à jour"
    btn.OnAction = "MajTout"
    btn.Font.Size = 10
    btn.Font.Bold = True

    ' ============================ NETTOYAGE ET ORDRE ============================
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        If ThisWorkbook.Worksheets(i).Name <> SH_EQ And ThisWorkbook.Worksheets(i).Name <> SH_FER _
           And ThisWorkbook.Worksheets(i).Name <> SH_SAI _
           And ThisWorkbook.Worksheets(i).Name <> SH_CHA _
           And ThisWorkbook.Worksheets(i).Name <> SH_RES Then
            If Application.WorksheetFunction.CountA(ThisWorkbook.Worksheets(i).Cells) = 0 Then
                ThisWorkbook.Worksheets(i).Delete
            End If
        End If
    Next i
    Application.DisplayAlerts = True

    ThisWorkbook.Worksheets(SH_SAI).Move Before:=ThisWorkbook.Worksheets(1)
    ThisWorkbook.Worksheets(SH_CHA).Move After:=ThisWorkbook.Worksheets(SH_SAI)
    ThisWorkbook.Worksheets(SH_RES).Move After:=ThisWorkbook.Worksheets(SH_CHA)
    ThisWorkbook.Worksheets(SH_EQ).Move After:=ThisWorkbook.Worksheets(SH_RES)
    ThisWorkbook.Worksheets(SH_FER).Move After:=ThisWorkbook.Worksheets(SH_EQ)

    ' Première mise à jour : dates, grille de charge et résumé
    MajTout

    ' Volets figés
    ThisWorkbook.Worksheets(SH_SAI).Activate
    ThisWorkbook.Worksheets(SH_SAI).Range("C3").Select
    ActiveWindow.FreezePanes = True
    ThisWorkbook.Worksheets(SH_CHA).Activate
    ThisWorkbook.Worksheets(SH_CHA).Range("B4").Select
    ActiveWindow.FreezePanes = True
    ThisWorkbook.Worksheets(SH_SAI).Activate
    ThisWorkbook.Worksheets(SH_SAI).Range("A3").Select

    Application.ScreenUpdating = True
    MsgBox "Le classeur est prêt !" & vbCrLf & vbCrLf & _
           "- Saisissez vos tâches dans la feuille Saisie" & vbCrLf & _
           "- Configurez l'équipe, les congés, formations et jours fériés" & vbCrLf & _
           "- Cliquez sur 'Mettre à jour le planning' après chaque modification" & vbCrLf & vbCrLf & _
           "Pensez à enregistrer le fichier au format .xlsm.", vbInformation, "Planning d'équipe"
    Exit Sub
Erreur:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Erreur pendant la construction : " & Err.Description, vbCritical
End Sub

Private Function FeuilleNeuve(nom As String, coulOnglet As Long) As Worksheet
    Dim s As Worksheet
    Set s = Feuille(nom)
    If Not s Is Nothing Then
        Application.DisplayAlerts = False
        s.Delete
        Application.DisplayAlerts = True
    End If
    Set FeuilleNeuve = ThisWorkbook.Worksheets.Add
    FeuilleNeuve.Name = nom
    FeuilleNeuve.Tab.Color = coulOnglet
End Function
