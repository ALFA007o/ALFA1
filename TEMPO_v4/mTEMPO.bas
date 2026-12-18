Attribute VB_Name = "mTEMPO"
'====================================================================
'  TEMPO v4 : pilotage de la maturité POPI
'
'  Module unique qui remplace tout le code de ThisWorkbook, Feuil2,
'  Feuil8 et Feuil10 de TEMPOv3.
'
'  Principes :
'   - une seule lecture et une seule écriture par colonne (tableaux) ;
'   - aucune boucle cellule par cellule sur les grosses feuilles ;
'   - on n'écrit que les colonnes réellement calculées ;
'   - état Excel (calcul, écran, événements) toujours restauré ;
'   - un seul message de synthèse par bouton, même en enchaînement.
'
'  Boutons (noms inchangés) :
'   Actualiser_Tout, Calcul_Complet_Rapide,
'   Actualiser_Niveau_Indus_DashBoard, Actualiser_Surclassements_Dashboard,
'   Importer_Analyse_BOST, Analyser_Evolution_BOST, Extraire_Evolutions,
'   Archiver_Analyse_BOST, Generer_Extraction_INDUS
'
'  Nouveaux :
'   Pipeline_Complet      : codes 1-2-3 + taux + niveau indus + surclassements
'   Optimiser_Classeur    : nettoyage ponctuel (MFC mortes, lignes fantômes)
'   Installer_TEMPO_v4    : rebranche les boutons sur ce module
'====================================================================
Option Explicit

'--------------------------------------------------------------------
' Noms de feuilles
'--------------------------------------------------------------------
Private Const F_BOST As String = "BOST"
Private Const F_BASE As String = "BASE CENTRALE"
Private Const F_POPI As String = "OP POPI GAMME"
Private Const F_OPS As String = "Ops annulées"
Private Const F_DASH As String = "DASHBOARD"
Private Const F_NIVEAU As String = "NIVEAU INDUS"
Private Const F_ANALYSE As String = "Analyse BOST"
Private Const F_HISTO As String = "Historique BOST"
Private Const F_SYNTHESE As String = "Synthèse Évolutions"
Private Const F_CLES As String = "HISTORIQUE_BOST"

'--------------------------------------------------------------------
' Statuts
'--------------------------------------------------------------------
Private Const ST_AJOUTE As String = "POPI AJOUTÉ"
Private Const ST_SUPPRIME As String = "POPI SUPPRIMÉ"
Private Const ST_MODIFIE As String = "DONNÉES MODIFIÉES"
Private Const ST_MOTEUR As String = "NOUVEAU MOTEUR"

'--------------------------------------------------------------------
' Étapes enchaînables
'--------------------------------------------------------------------
Private Const E_BOST_BASE As Long = 1
Private Const E_BASE_POPI As Long = 2
Private Const E_OPS As Long = 3
Private Const E_TAUX As Long = 4
Private Const E_NIVEAU As Long = 5
Private Const E_SURCLASSEMENT As Long = 6
Private Const E_ANALYSE As Long = 7
Private Const E_SYNTHESE As Long = 8

'--------------------------------------------------------------------
' État Excel sauvegardé (imbrication autorisée)
'--------------------------------------------------------------------
Private mProfondeur As Long
Private mCalcul As XlCalculation
Private mEcran As Boolean
Private mEvenements As Boolean
Private mBarre As Variant


'====================================================================
'  BOUTONS
'====================================================================

Public Sub Actualiser_Tout()
    Executer "Actualisation complète", E_BOST_BASE, E_BASE_POPI, E_OPS
End Sub

Public Sub Pipeline_Complet()
    Executer "Pipeline complet", E_BOST_BASE, E_BASE_POPI, E_OPS, _
             E_TAUX, E_NIVEAU, E_SURCLASSEMENT
End Sub

Public Sub Actualiser_Base_Central()
    Executer "Code 1", E_BOST_BASE
End Sub

Public Sub ExtraireOperationsBaseCentralToF2()
    Executer "Code 2", E_BASE_POPI
End Sub

Public Sub CheckMatch_BaseCentral_OpsAnnulees()
    Executer "Code 3", E_OPS
End Sub

Public Sub Calcul_Complet_Rapide()
    Executer "Calcul des taux", E_TAUX
End Sub

Public Sub Actualiser_Niveau_Indus_DashBoard()
    Executer "Niveau d'industrialisation", E_NIVEAU
End Sub

Public Sub Actualiser_Surclassements_Dashboard()
    Executer "Surclassements Dashboard", E_SURCLASSEMENT
End Sub

Public Sub Analyser_Evolution_BOST()
    Executer "Analyse BOST", E_ANALYSE
End Sub

Public Sub Extraire_Evolutions()
    Executer "Extraction des évolutions", E_SYNTHESE
End Sub


'====================================================================
'  MOTEUR D'EXÉCUTION
'====================================================================

Private Sub Executer(ByVal titre As String, ParamArray etapes() As Variant)

    Dim e As Variant, rapport As String, enCours As String
    Dim numero As Long, description As String

    On Error GoTo Erreur
    ModeRapide

    For Each e In etapes
        enCours = NomEtape(CLng(e))
        Application.StatusBar = titre & " : " & enCours & "..."
        rapport = rapport & "- " & LancerEtape(CLng(e)) & vbCrLf
    Next e

    ModeNormal
    MsgBox rapport, vbInformation, titre
    Exit Sub

Erreur:
    numero = Err.Number
    description = Err.Description
    ModeNormal
    If numero >= vbObjectError And numero < vbObjectError + 65536 Then
        ' Arrêt prévu (feuille vide, donnée manquante) : message simple.
        MsgBox enCours & " : " & description & _
               IIf(Len(rapport) > 0, vbCrLf & vbCrLf & "Déjà effectué :" & vbCrLf & rapport, ""), _
               vbExclamation, titre
    Else
        MsgBox "Étape : " & enCours & vbCrLf & _
               "Erreur " & numero & " : " & description & _
               IIf(Len(rapport) > 0, vbCrLf & vbCrLf & "Déjà effectué :" & vbCrLf & rapport, ""), _
               vbCritical, titre
    End If

End Sub

Private Function NomEtape(ByVal etape As Long) As String
    Select Case etape
        Case E_BOST_BASE: NomEtape = "BOST -> BASE CENTRALE"
        Case E_BASE_POPI: NomEtape = "BASE CENTRALE -> OP POPI GAMME"
        Case E_OPS: NomEtape = "Contrôle Ops annulées"
        Case E_TAUX: NomEtape = "Taux d'annulation"
        Case E_NIVEAU: NomEtape = "Niveau d'industrialisation"
        Case E_SURCLASSEMENT: NomEtape = "Surclassements Dashboard"
        Case E_ANALYSE: NomEtape = "Évolutions BOST"
        Case E_SYNTHESE: NomEtape = "Synthèse des évolutions"
    End Select
End Function

Private Function LancerEtape(ByVal etape As Long) As String
    Select Case etape
        Case E_BOST_BASE: LancerEtape = Etape_BostVersBase()
        Case E_BASE_POPI: LancerEtape = Etape_BaseVersPopi()
        Case E_OPS: LancerEtape = Etape_OpsAnnulees()
        Case E_TAUX: LancerEtape = Etape_Taux()
        Case E_NIVEAU: LancerEtape = Etape_NiveauIndus()
        Case E_SURCLASSEMENT: LancerEtape = Etape_Surclassements()
        Case E_ANALYSE: LancerEtape = Etape_AnalyseEvolution()
        Case E_SYNTHESE: LancerEtape = Etape_Synthese()
    End Select
End Function

Private Sub ModeRapide()
    If mProfondeur = 0 Then
        mCalcul = Application.Calculation
        mEcran = Application.ScreenUpdating
        mEvenements = Application.EnableEvents
        mBarre = Application.StatusBar
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    End If
    mProfondeur = mProfondeur + 1
End Sub

Private Sub ModeNormal()
    If mProfondeur = 0 Then Exit Sub
    mProfondeur = mProfondeur - 1
    If mProfondeur > 0 Then Exit Sub
    On Error Resume Next
    Application.CutCopyMode = False
    If Application.Calculation <> mCalcul Then Application.Calculation = mCalcul
    Application.EnableEvents = mEvenements
    Application.ScreenUpdating = mEcran
    Application.StatusBar = mBarre
    On Error GoTo 0
End Sub


'====================================================================
'  CODE 1 : BOST -> BASE CENTRALE
'  Clé BOST = A | J | N | X ; mémoire des clés dans HISTORIQUE_BOST.
'====================================================================

Private Function Etape_BostVersBase() As String

    Dim wsBost As Worksheet, wsBase As Worksheet, wsCles As Worksheet
    Dim bost As Variant, cles As Variant
    Dim nouvelles() As Variant, nouvellesCles() As Variant
    Dim vues As Object, cle As String
    Dim derniereBost As Long, derniereCle As Long, destination As Long
    Dim i As Long, n As Long

    Set wsBost = Feuille(F_BOST)
    Set wsBase = Feuille(F_BASE)
    Set wsCles = FeuilleCles()

    derniereBost = FinColonnes(wsBost, 1)
    If derniereBost < 2 Then
        Etape_BostVersBase = "BOST est vide : rien à importer."
        Exit Function
    End If

    Set vues = NouveauDico(vbTextCompare)
    derniereCle = FinColonnes(wsCles, 1)
    If derniereCle >= 2 Then
        cles = LireColonne(wsCles, 1, 2, derniereCle)
        For i = 1 To UBound(cles, 1)
            If Not IsError(cles(i, 1)) Then
                cle = Trim$(CStr(cles(i, 1)))
                If Len(cle) > 0 Then vues(cle) = True
            End If
        Next i
    End If
    If derniereCle < 1 Then derniereCle = 1

    bost = wsBost.Range("A2:X" & derniereBost).Value
    ReDim nouvelles(1 To UBound(bost, 1), 1 To 26)
    ReDim nouvellesCles(1 To UBound(bost, 1), 1 To 1)

    For i = 1 To UBound(bost, 1)
        cle = CleBost(bost(i, 1), bost(i, 10), bost(i, 14), bost(i, 24))
        If Len(cle) > 0 Then
            If Not vues.Exists(cle) Then
                vues.Add cle, True
                n = n + 1
                nouvelles(n, 1) = bost(i, 1)
                nouvelles(n, 2) = bost(i, 10)
                nouvelles(n, 3) = bost(i, 14)
                nouvelles(n, 4) = bost(i, 24)
                nouvelles(n, 26) = "SOURCE"
                nouvellesCles(n, 1) = cle
            End If
        End If
    Next i

    If n = 0 Then
        Etape_BostVersBase = "BOST est déjà à jour : aucune nouvelle ligne."
        Exit Function
    End If

    destination = DerniereLigneBase(wsBase) + 1
    If destination < 2 Then destination = 2

    ' Base d'abord : si l'écriture échoue, la mémoire des clés reste cohérente.
    wsBase.Cells(destination, 1).Resize(n, 26).Value = nouvelles
    wsCles.Cells(derniereCle + 1, 1).Resize(n, 1).Value = nouvellesCles

    Etape_BostVersBase = n & " ligne(s) SOURCE ajoutée(s) dans BASE CENTRALE (ligne " & destination & ")."

End Function


'====================================================================
'  CODE 2 : BASE CENTRALE -> OP POPI GAMME
'  Chaque ligne SOURCE est éclatée en une ligne par opération du POPI.
'  Les lignes avant la première SOURCE ne sont ni relues ni réécrites.
'====================================================================

Private Function Etape_BaseVersPopi() As String

    Dim wsBase As Worksheet, wsPopi As Worksheet
    Dim base As Variant, popi As Variant, sortie() As Variant, op As Variant
    Dim operations As Object, liste As Collection
    Dim derniereBase As Long, dernierePopi As Long, premiereSource As Long
    Dim i As Long, j As Long, k As Long, total As Long
    Dim nbGenerees As Long, nbNonTrouvees As Long
    Dim article As String

    Set wsBase = Feuille(F_BASE)
    Set wsPopi = Feuille(F_POPI)

    derniereBase = DerniereLigneBase(wsBase)
    dernierePopi = FinColonnes(wsPopi, 12)
    If derniereBase < 2 Then Err.Raise vbObjectError + 1, , "BASE CENTRALE est vide."
    If dernierePopi < 2 Then Err.Raise vbObjectError + 2, , "OP POPI GAMME est vide."

    ' Repérer la première ligne SOURCE sans charger toute la base.
    base = LireColonne(wsBase, 26, 2, derniereBase)
    For i = 1 To UBound(base, 1)
        If Statut(base(i, 1)) = "SOURCE" Then premiereSource = i + 1: Exit For
    Next i
    If premiereSource = 0 Then
        Etape_BaseVersPopi = "Aucune ligne SOURCE à éclater."
        Exit Function
    End If

    ' Opérations par POPI (colonne L) : gamme A, opé C, désignation G.
    popi = wsPopi.Range("A2:L" & dernierePopi).Value
    Set operations = NouveauDico(vbTextCompare)
    For i = 1 To UBound(popi, 1)
        If Not IsError(popi(i, 12)) Then
            article = Trim$(CStr(popi(i, 12)))
            If Len(article) > 0 Then
                If Not operations.Exists(article) Then operations.Add article, New Collection
                operations(article).Add Array(popi(i, 1), popi(i, 3), popi(i, 7))
            End If
        End If
    Next i

    base = wsBase.Range("A" & premiereSource & ":Z" & derniereBase).Value

    For i = 1 To UBound(base, 1)
        If Statut(base(i, 26)) = "SOURCE" Then
            article = TexteSur(base(i, 4))
            If operations.Exists(article) Then
                total = total + operations(article).Count
            Else
                total = total + 1
            End If
        Else
            total = total + 1
        End If
    Next i

    ReDim sortie(1 To total, 1 To 26)

    ' 1) Lignes déjà traitées (y compris sans statut : on ne perd rien).
    For i = 1 To UBound(base, 1)
        If Statut(base(i, 26)) <> "SOURCE" Then
            k = k + 1
            For j = 1 To 26: sortie(k, j) = base(i, j): Next j
        End If
    Next i

    ' 2) Lignes générées.
    For i = 1 To UBound(base, 1)
        If Statut(base(i, 26)) = "SOURCE" Then
            article = TexteSur(base(i, 4))
            If operations.Exists(article) Then
                Set liste = operations(article)
                For Each op In liste
                    k = k + 1
                    For j = 1 To 26: sortie(k, j) = base(i, j): Next j
                    sortie(k, 5) = op(0)
                    sortie(k, 6) = op(1)
                    sortie(k, 7) = op(2)
                    sortie(k, 8) = Empty
                    sortie(k, 9) = Empty
                    sortie(k, 26) = "GENEREE"
                    nbGenerees = nbGenerees + 1
                Next op
            Else
                k = k + 1
                For j = 1 To 26: sortie(k, j) = base(i, j): Next j
                sortie(k, 8) = Empty
                sortie(k, 9) = Empty
                sortie(k, 26) = "NON TROUVE"
                nbNonTrouvees = nbNonTrouvees + 1
            End If
        End If
    Next i

    wsBase.Cells(premiereSource, 1).Resize(total, 26).Value = sortie

    Etape_BaseVersPopi = nbGenerees & " ligne(s) générée(s), " & _
                         nbNonTrouvees & " POPI non trouvé(s) dans OP POPI GAMME."

End Function


'====================================================================
'  CODE 3 : BASE CENTRALE <-> Ops annulées
'  Clé base A|E|G = clé Ops F|J|M ; H = OUI/NON, I = catégorie (P).
'  Seules les colonnes H:I sont réécrites.
'====================================================================

Private Function Etape_OpsAnnulees() As String

    Dim wsBase As Worksheet, wsOps As Worksheet
    Dim oF As Variant, oJ As Variant, oM As Variant, oP As Variant
    Dim bA As Variant, bE As Variant, bG As Variant, bZ As Variant, bHI As Variant
    Dim annulees As Object, cle As String
    Dim derniereBase As Long, derniereOps As Long, i As Long
    Dim nbOui As Long, nbNon As Long

    Set wsBase = Feuille(F_BASE)
    Set wsOps = Feuille(F_OPS)

    derniereBase = DerniereLigneBase(wsBase)
    derniereOps = FinColonnes(wsOps, 6)
    If derniereBase < 2 Then Err.Raise vbObjectError + 1, , "BASE CENTRALE est vide."
    If derniereOps < 2 Then Err.Raise vbObjectError + 3, , "Ops annulées est vide."

    oF = LireColonne(wsOps, 6, 2, derniereOps)
    oJ = LireColonne(wsOps, 10, 2, derniereOps)
    oM = LireColonne(wsOps, 13, 2, derniereOps)
    oP = LireColonne(wsOps, 16, 2, derniereOps)

    Set annulees = NouveauDico(vbTextCompare)
    For i = 1 To UBound(oF, 1)
        cle = CleOps(oF(i, 1), oJ(i, 1), oM(i, 1))
        If Len(cle) > 0 Then
            If Not annulees.Exists(cle) Then annulees.Add cle, oP(i, 1)
        End If
    Next i

    bA = LireColonne(wsBase, 1, 2, derniereBase)
    bE = LireColonne(wsBase, 5, 2, derniereBase)
    bG = LireColonne(wsBase, 7, 2, derniereBase)
    bZ = LireColonne(wsBase, 26, 2, derniereBase)
    bHI = wsBase.Range("H2:I" & derniereBase).Value

    For i = 1 To UBound(bA, 1)
        If Statut(bZ(i, 1)) = "GENEREE" Then
            cle = CleOps(bA(i, 1), bE(i, 1), bG(i, 1))
            If annulees.Exists(cle) Then
                bHI(i, 1) = "OUI"
                bHI(i, 2) = annulees(cle)
                nbOui = nbOui + 1
            Else
                bHI(i, 1) = "NON"
                bHI(i, 2) = Empty
                nbNon = nbNon + 1
            End If
        End If
    Next i

    wsBase.Range("H2:I" & derniereBase).Value = bHI

    Etape_OpsAnnulees = "Ops annulées : " & nbOui & " OUI, " & nbNon & " NON."

End Function


'====================================================================
'  TAUX D'ANNULATION (ex Calcul_Complet_Rapide)
'  J = nb annulations BDD SES (gamme|désignation)
'  K = nb OUI par moteur|POPI (plafonné à L)
'  L = nb opérations du POPI
'  M = K / L
'  N = moyenne des M > 0 du POPI  -> recopiée en DASHBOARD!E
'====================================================================

Private Function Etape_Taux() As String

    Dim wsBase As Worksheet, wsOps As Worksheet, wsPopi As Worksheet, wsDash As Worksheet
    Dim base As Variant, oJ As Variant, oM As Variant, pL As Variant, dashA As Variant
    Dim sortie() As Variant, dashE() As Variant
    Dim nbAnnul As Object, nbOps As Object, nbOui As Object, somme As Object, compte As Object
    Dim derniereBase As Long, derniereOps As Long, dernierePopi As Long, derniereDash As Long
    Dim i As Long, cle As String, popi As String, taux As Double

    Set wsBase = Feuille(F_BASE)
    Set wsOps = Feuille(F_OPS)
    Set wsPopi = Feuille(F_POPI)
    Set wsDash = Feuille(F_DASH)

    derniereBase = FinColonnes(wsBase, 1)
    If derniereBase < 2 Then Err.Raise vbObjectError + 1, , "BASE CENTRALE est vide."
    derniereOps = FinColonnes(wsOps, 10)
    dernierePopi = FinColonnes(wsPopi, 12)
    derniereDash = FinColonnes(wsDash, 1)

    base = wsBase.Range("A2:H" & derniereBase).Value
    ReDim sortie(1 To UBound(base, 1), 1 To 5)   ' J:N

    ' Annulations BDD SES par gamme | désignation.
    Set nbAnnul = NouveauDico(vbTextCompare)
    If derniereOps >= 2 Then
        oJ = LireColonne(wsOps, 10, 2, derniereOps)
        oM = LireColonne(wsOps, 13, 2, derniereOps)
        For i = 1 To UBound(oJ, 1)
            If Not IsError(oJ(i, 1)) And Not IsError(oM(i, 1)) Then
                cle = Normal(oJ(i, 1)) & "|" & Normal(oM(i, 1))
                If cle <> "|" Then nbAnnul(cle) = nbAnnul(cle) + 1
            End If
        Next i
    End If

    ' Opérations par POPI.
    Set nbOps = NouveauDico(vbTextCompare)
    If dernierePopi >= 2 Then
        pL = LireColonne(wsPopi, 12, 2, dernierePopi)
        For i = 1 To UBound(pL, 1)
            popi = Normal(pL(i, 1))
            If popi <> "" Then nbOps(popi) = nbOps(popi) + 1
        Next i
    End If

    ' OUI par moteur | POPI.
    Set nbOui = NouveauDico(vbTextCompare)
    For i = 1 To UBound(base, 1)
        If Not IsError(base(i, 8)) Then
            If UCase$(Trim$(CStr(base(i, 8)))) = "OUI" Then
                cle = Normal(base(i, 1)) & "|" & Normal(base(i, 4))
                nbOui(cle) = nbOui(cle) + 1
            End If
        End If
    Next i

    Set somme = NouveauDico(vbTextCompare)
    Set compte = NouveauDico(vbTextCompare)

    For i = 1 To UBound(base, 1)
        popi = Normal(base(i, 4))

        ' J
        cle = Normal(base(i, 5)) & "|" & Normal(base(i, 7))
        If nbAnnul.Exists(cle) Then sortie(i, 1) = nbAnnul(cle) Else sortie(i, 1) = 0

        ' L
        If popi = "" Then
            sortie(i, 3) = ""
        ElseIf nbOps.Exists(popi) Then
            sortie(i, 3) = nbOps(popi)
        Else
            sortie(i, 3) = 0
        End If

        ' K (plafonné à L)
        cle = Normal(base(i, 1)) & "|" & popi
        If nbOui.Exists(cle) Then sortie(i, 2) = nbOui(cle) Else sortie(i, 2) = 0

        ' M
        sortie(i, 4) = ""
        If IsNumeric(sortie(i, 3)) Then
            If CDbl(sortie(i, 3)) > 0 Then
                If sortie(i, 2) > sortie(i, 3) Then sortie(i, 2) = sortie(i, 3)
                taux = CDbl(sortie(i, 2)) / CDbl(sortie(i, 3))
                If taux > 1 Then taux = 1
                If taux < 0 Then taux = 0
                sortie(i, 4) = taux
                If taux > 0 And popi <> "" Then
                    somme(popi) = somme(popi) + taux
                    compte(popi) = compte(popi) + 1
                End If
            End If
        End If
    Next i

    ' N
    For i = 1 To UBound(base, 1)
        sortie(i, 5) = MoyenneBornee(somme, compte, Normal(base(i, 4)))
    Next i

    wsBase.Range("J2:N" & derniereBase).Value = sortie
    wsBase.Range("M2:N" & derniereBase).NumberFormat = "0.00%"

    ' DASHBOARD!E
    If derniereDash >= 4 Then
        dashA = LireColonne(wsDash, 1, 4, derniereDash)
        ReDim dashE(1 To UBound(dashA, 1), 1 To 1)
        For i = 1 To UBound(dashA, 1)
            dashE(i, 1) = MoyenneBornee(somme, compte, Normal(dashA(i, 1)))
        Next i
        With wsDash.Range("E4:E" & derniereDash)
            .Value = dashE
            .NumberFormat = "0.00%"
        End With
    End If

    Etape_Taux = "Taux recalculés sur " & UBound(base, 1) & " ligne(s), " & _
                 compte.Count & " POPI avec annulations."

End Function

Private Function MoyenneBornee(ByVal somme As Object, ByVal compte As Object, ByVal popi As String) As Double
    If popi = "" Then Exit Function
    If Not compte.Exists(popi) Then Exit Function
    MoyenneBornee = somme(popi) / compte(popi)
    If MoyenneBornee > 1 Then MoyenneBornee = 1
    If MoyenneBornee < 0 Then MoyenneBornee = 0
End Function


'====================================================================
'  NIVEAU D'INDUSTRIALISATION -> DASHBOARD!G
'  Correction v4 : correspondance exacte d'abord. L'ancienne clé sur
'  20 caractères confondait p.ex. ..._INT0500 et ..._INT0507.
'  Les 20 premiers caractères ne servent plus que de secours.
'====================================================================

Private Function Etape_NiveauIndus() As String

    Dim wsDash As Worksheet, wsNiveau As Worksheet
    Dim niveau As Variant, dashA As Variant, resultat() As Variant
    Dim exact As Object, prefixe As Object
    Dim derniereDash As Long, derniereNiveau As Long, i As Long, c As Long
    Dim cle As String, popi As String
    Dim nbExact As Long, nbApprox As Long, nbAbsent As Long

    Set wsDash = Feuille(F_DASH)
    Set wsNiveau = Feuille(F_NIVEAU)

    derniereDash = FinColonnes(wsDash, 1)
    derniereNiveau = FinColonnes(wsNiveau, 2, 3)
    If derniereDash < 4 Then Err.Raise vbObjectError + 4, , "Aucun POPI dans le DASHBOARD."
    If derniereNiveau < 2 Then Err.Raise vbObjectError + 5, , "NIVEAU INDUS est vide."

    niveau = wsNiveau.Range("B2:I" & derniereNiveau).Value
    Set exact = NouveauDico(vbTextCompare)
    Set prefixe = NouveauDico(vbTextCompare)

    For i = 1 To UBound(niveau, 1)
        For c = 1 To 2                       ' B = POPI, C = POPI2
            cle = CleP(niveau(i, c))
            If Len(cle) > 0 Then
                If Not exact.Exists(cle) Then exact.Add cle, niveau(i, 8)
                If Len(cle) >= 20 Then
                    If Not prefixe.Exists(Left$(cle, 20)) Then prefixe.Add Left$(cle, 20), niveau(i, 8)
                End If
            End If
        Next c
    Next i

    dashA = LireColonne(wsDash, 1, 4, derniereDash)
    ReDim resultat(1 To UBound(dashA, 1), 1 To 1)

    For i = 1 To UBound(dashA, 1)
        popi = CleP(dashA(i, 1))
        If Len(popi) = 0 Then
            resultat(i, 1) = Empty
        ElseIf exact.Exists(popi) Then
            resultat(i, 1) = exact(popi)
            nbExact = nbExact + 1
        ElseIf Len(popi) >= 20 And prefixe.Exists(Left$(popi, 20)) Then
            resultat(i, 1) = prefixe(Left$(popi, 20))
            nbApprox = nbApprox + 1
        Else
            resultat(i, 1) = "Non trouvé"
            nbAbsent = nbAbsent + 1
        End If
    Next i

    wsDash.Range("G4").Resize(UBound(resultat, 1), 1).Value = resultat

    Etape_NiveauIndus = "Niveau indus : " & nbExact & " exact(s), " & nbApprox & _
                        " par préfixe, " & nbAbsent & " non trouvé(s)."

End Function


'====================================================================
'  SURCLASSEMENTS -> DASHBOARD F (RETEX), H (Indus), J (Commentaires)
'  Dernière observation archivée par POPI.
'====================================================================

Private Function Etape_Surclassements() As String

    Dim historique As Worksheet, dashboard As Worksheet
    Dim donnees As Variant, popis As Variant, entree As Variant
    Dim dRetex As Object, dIndus As Object, dCommentaires As Object
    Dim rRetex() As Variant, rIndus() As Variant, rCommentaires() As Variant
    Dim derniereArchive As Long, derniereDash As Long, i As Long
    Dim cle As String, dateArchive As Double

    Set historique = Feuille(F_HISTO)
    Set dashboard = Feuille(F_DASH)

    derniereArchive = FinColonnes(historique, 24)
    derniereDash = FinColonnes(dashboard, 1)
    If derniereDash < 4 Then Err.Raise vbObjectError + 4, , "Aucun POPI dans le DASHBOARD."

    Set dRetex = NouveauDico(vbBinaryCompare)
    Set dIndus = NouveauDico(vbBinaryCompare)
    Set dCommentaires = NouveauDico(vbBinaryCompare)

    If derniereArchive >= 2 Then
        donnees = historique.Range("X2:AT" & derniereArchive).Value2
        For i = 1 To UBound(donnees, 1)
            cle = CleP(donnees(i, 1))                                 ' X
            If cle <> "" And CleP(donnees(i, 15)) <> ST_SUPPRIME Then  ' AL
                If EstNombre(donnees(i, 23)) Then                    ' AT
                    dateArchive = CDbl(donnees(i, 23))
                    If dateArchive > 0 Then
                        Enregistrer dRetex, cle, dateArchive, donnees(i, 11)           ' AH
                        If CleP(donnees(i, 20)) <> "" Then _
                            Enregistrer dCommentaires, cle, dateArchive, donnees(i, 20) ' AQ
                        If CleP(donnees(i, 13)) <> "" Then _
                            Enregistrer dIndus, cle, dateArchive, donnees(i, 13)        ' AJ
                    End If
                End If
            End If
        Next i
    End If

    popis = LireColonne(dashboard, 1, 4, derniereDash)
    ReDim rRetex(1 To UBound(popis, 1), 1 To 1)
    ReDim rIndus(1 To UBound(popis, 1), 1 To 1)
    ReDim rCommentaires(1 To UBound(popis, 1), 1 To 1)

    For i = 1 To UBound(popis, 1)
        cle = CleP(popis(i, 1))
        If dRetex.Exists(cle) Then entree = dRetex(cle): rRetex(i, 1) = entree(1)
        If dCommentaires.Exists(cle) Then entree = dCommentaires(cle): rCommentaires(i, 1) = entree(1)
        If dIndus.Exists(cle) Then entree = dIndus(cle): rIndus(i, 1) = entree(1)
    Next i

    dashboard.Range("F4:F" & derniereDash).Value2 = rRetex
    dashboard.Range("H4:H" & derniereDash).Value2 = rIndus
    dashboard.Range("J4:J" & derniereDash).Value2 = rCommentaires

    Etape_Surclassements = "Surclassements et commentaires mis à jour (" & dRetex.Count & " POPI archivés)."

End Function

Private Sub Enregistrer(ByVal registre As Object, ByVal cle As String, _
                        ByVal dateArchive As Double, ByVal valeur As Variant)
    Dim precedente As Variant
    If registre.Exists(cle) Then
        precedente = registre(cle)
        If dateArchive < CDbl(precedente(0)) Then Exit Sub
    End If
    If CleP(valeur) = "" Then valeur = Empty
    registre(cle) = Array(dateArchive, valeur)
End Sub


'====================================================================
'  ANALYSE DES ÉVOLUTIONS BOST
'  Compare Analyse BOST au dernier archivage de Historique BOST.
'  v3 : ~6 accès cellule par ligne d'historique (54 000 lignes).
'  v4 : 7 lectures de colonnes au total, 2 écritures.
'====================================================================

Private Function Etape_AnalyseEvolution() As String

    Dim wsA As Worksheet, wsH As Worksheet
    Dim hA As Variant, hX As Variant, hAL As Variant, hAT As Variant
    Dim hAEAG As Variant, hAI As Variant, bloc As Variant
    Dim aA As Variant, aX As Variant, aAL As Variant, aAEAG As Variant, aAI As Variant
    Dim sortie() As Variant, supprimes() As Variant, lignesSupprimees() As Long
    Dim dHist As Object, dActuel As Object, dMotH As Object, dMotA As Object
    Dim derniereA As Long, derniereH As Long, n As Long, m As Long
    Dim i As Long, j As Long, h As Long, premiere As Long, derniere As Long
    Dim dateMax As Double, moteur As String, popi As String, cle As String
    Dim k As Variant, modif As Boolean
    Dim nbAjoutes As Long, nbSupprimes As Long, nbModifies As Long, nbMoteurs As Long

    Set wsA = Feuille(F_ANALYSE)
    Set wsH = Feuille(F_HISTO)
    If wsA.FilterMode Then wsA.ShowAllData

    derniereA = FinColonnes(wsA, 1)
    derniereH = FinColonnes(wsH, 1, 24)
    If derniereA < 3 Then Err.Raise vbObjectError + 6, , "Aucune donnée dans Analyse BOST."
    If derniereH < 2 Then Err.Raise vbObjectError + 7, , "Historique BOST est vide : rien à comparer."

    '--- Historique : dernière date d'archivage --------------------
    hA = LireColonne(wsH, 1, 2, derniereH)
    hX = LireColonne(wsH, 24, 2, derniereH)
    hAL = LireColonne(wsH, 38, 2, derniereH)
    hAT = LireColonne(wsH, 46, 2, derniereH, True)

    For i = 1 To UBound(hA, 1)
        If LigneArchiveValide(hX(i, 1), hAL(i, 1), hAT(i, 1)) Then
            If CDbl(hAT(i, 1)) > dateMax Then dateMax = CDbl(hAT(i, 1))
        End If
    Next i
    If dateMax = 0 Then Err.Raise vbObjectError + 8, , "Aucune date d'archivage en colonne AT de Historique BOST."

    hAEAG = wsH.Range("AE2:AG" & derniereH).Value
    hAI = LireColonne(wsH, 35, 2, derniereH)

    Set dHist = NouveauDico(vbBinaryCompare)
    Set dMotH = NouveauDico(vbBinaryCompare)
    For i = 1 To UBound(hA, 1)
        If LigneArchiveValide(hX(i, 1), hAL(i, 1), hAT(i, 1)) Then
            If CDbl(hAT(i, 1)) = dateMax Then
                moteur = Trim$(TexteSur(hA(i, 1)))
                popi = Trim$(TexteSur(hX(i, 1)))
                If moteur <> "" And popi <> "" Then
                    cle = moteur & "||" & popi
                    If Not dHist.Exists(cle) Then dHist.Add cle, i
                    dMotH(moteur) = True
                End If
            End If
        End If
    Next i

    '--- Analyse : retirer les POPI SUPPRIMÉ de l'analyse précédente
    aAL = LireColonne(wsA, 38, 3, derniereA)
    EffacerLignesStatut wsA, aAL, ST_SUPPRIME, 3
    derniereA = FinColonnes(wsA, 1)
    If derniereA < 3 Then Err.Raise vbObjectError + 6, , "Aucune donnée dans Analyse BOST."

    aA = LireColonne(wsA, 1, 3, derniereA)
    aX = LireColonne(wsA, 24, 3, derniereA)
    aAEAG = wsA.Range("AE3:AG" & derniereA).Value
    aAI = LireColonne(wsA, 35, 3, derniereA)
    n = UBound(aA, 1)

    ReDim sortie(1 To n + dHist.Count, 1 To 5)   ' AL:AP
    Set dActuel = NouveauDico(vbBinaryCompare)
    Set dMotA = NouveauDico(vbBinaryCompare)

    For i = 1 To n
        moteur = Trim$(TexteSur(aA(i, 1)))
        popi = Trim$(TexteSur(aX(i, 1)))
        If moteur <> "" And popi <> "" Then
            cle = moteur & "||" & popi
            If Not dActuel.Exists(cle) Then dActuel.Add cle, i
            dMotA(moteur) = True

            If Not dMotH.Exists(moteur) Then
                sortie(i, 1) = ST_MOTEUR
                nbMoteurs = nbMoteurs + 1
            ElseIf Not dHist.Exists(cle) Then
                sortie(i, 1) = ST_AJOUTE
                nbAjoutes = nbAjoutes + 1
            Else
                h = dHist(cle)
                modif = False
                If ValeursDifferentes(hAEAG(h, 1), aAEAG(i, 1)) Then
                    sortie(i, 2) = TexteEvolution(hAEAG(h, 1), aAEAG(i, 1)): modif = True
                End If
                If ValeursDifferentes(hAEAG(h, 2), aAEAG(i, 2)) Then
                    sortie(i, 3) = TexteEvolution(hAEAG(h, 2), aAEAG(i, 2)): modif = True
                End If
                If ValeursDifferentes(hAEAG(h, 3), aAEAG(i, 3)) Then
                    sortie(i, 4) = FormatPourcentage(hAEAG(h, 3)) & " " & ChrW(8594) & " " & _
                                   FormatPourcentage(aAEAG(i, 3))
                    modif = True
                End If
                If Trim$(TexteSur(hAI(h, 1))) <> Trim$(TexteSur(aAI(i, 1))) Then
                    sortie(i, 5) = "MODIFIÉ": modif = True
                End If
                If modif Then
                    sortie(i, 1) = ST_MODIFIE
                    nbModifies = nbModifies + 1
                End If
            End If
        End If
    Next i

    '--- POPI supprimés : présents au dernier archivage, absents ici
    ReDim lignesSupprimees(1 To dHist.Count + 1)
    For Each k In dHist.Keys
        If Not dActuel.Exists(CStr(k)) Then
            h = dHist(k)
            If dMotA.Exists(Trim$(TexteSur(hA(h, 1)))) Then
                m = m + 1
                lignesSupprimees(m) = h + 1          ' ligne Excel
                sortie(n + m, 1) = ST_SUPPRIME
            End If
        End If
    Next k
    nbSupprimes = m

    If m > 0 Then
        premiere = lignesSupprimees(1): derniere = lignesSupprimees(1)
        For j = 2 To m
            If lignesSupprimees(j) < premiere Then premiere = lignesSupprimees(j)
            If lignesSupprimees(j) > derniere Then derniere = lignesSupprimees(j)
        Next j
        ' Le dernier archivage est un bloc contigu : une seule lecture A:AK.
        bloc = wsH.Range("A" & premiere & ":AK" & derniere).Value
        ReDim supprimes(1 To m, 1 To 37)
        For i = 1 To m
            For j = 1 To 37
                supprimes(i, j) = bloc(lignesSupprimees(i) - premiere + 1, j)
            Next j
        Next i
        wsA.Cells(derniereA + 1, 1).Resize(m, 37).Value = supprimes
    End If

    '--- Écriture AL:AP + couleurs (MFC : une règle par statut) ------
    wsA.Range("AL3").Resize(n + m, 5).Value = sortie
    ColorierStatuts wsA.Range("AL3").Resize(n + m, 1)
    wsA.Columns("AL:AP").AutoFit

    Etape_AnalyseEvolution = "Analyse : " & nbAjoutes & " ajouté(s), " & nbSupprimes & _
        " supprimé(s), " & nbModifies & " modifié(s), " & nbMoteurs & " nouveau(x) moteur(s)."

End Function

Private Function LigneArchiveValide(ByVal popi As Variant, ByVal statutPopi As Variant, _
                                    ByVal dateArchive As Variant) As Boolean
    If Not EstNombre(dateArchive) Then Exit Function
    If CDbl(dateArchive) <= 0 Then Exit Function
    If CleP(popi) = "" Then Exit Function
    If CleP(statutPopi) = ST_SUPPRIME Then Exit Function
    LigneArchiveValide = True
End Function

' Efface (comme la v3) les lignes A:AS dont le statut AL vaut "statutCible".
' Effacement groupé par paquets de zones, sans décaler les lignes.
Private Sub EffacerLignesStatut(ByVal ws As Worksheet, ByVal statuts As Variant, _
                                ByVal statutCible As String, ByVal premiereLigne As Long)
    Dim i As Long, r As Long, zone As Range, nbZones As Long
    For i = 1 To UBound(statuts, 1)
        If CleP(statuts(i, 1)) = statutCible Then
            r = i + premiereLigne - 1
            If zone Is Nothing Then
                Set zone = ws.Range("A" & r & ":AS" & r)
            Else
                Set zone = Union(zone, ws.Range("A" & r & ":AS" & r))
            End If
            nbZones = nbZones + 1
            If nbZones >= 200 Then zone.ClearContents: Set zone = Nothing: nbZones = 0
        End If
    Next i
    If Not zone Is Nothing Then zone.ClearContents
End Sub

Private Sub ColorierStatuts(ByVal plage As Range)
    Dim colonne As Range
    Set colonne = plage.Worksheet.Range(plage.Cells(1, 1), _
                  plage.Worksheet.Cells(plage.Worksheet.Rows.Count, plage.Column))
    colonne.Interior.Pattern = xlNone
    colonne.FormatConditions.Delete
    AjouterRegle plage, ST_AJOUTE, RGB(146, 208, 80)
    AjouterRegle plage, ST_SUPPRIME, RGB(255, 100, 100)
    AjouterRegle plage, ST_MODIFIE, RGB(255, 192, 0)
    AjouterRegle plage, ST_MOTEUR, RGB(180, 180, 180)
End Sub

Private Sub AjouterRegle(ByVal plage As Range, ByVal valeur As String, ByVal couleur As Long)
    With plage.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
                                    Formula1:="=""" & valeur & """")
        .Interior.Color = couleur
        .StopIfTrue = True
    End With
End Sub

Private Function ValeursDifferentes(ByVal ancienne As Variant, ByVal nouvelle As Variant) As Boolean
    If IsError(ancienne) Or IsError(nouvelle) Then
        ValeursDifferentes = (TexteSur(ancienne) <> TexteSur(nouvelle))
    ElseIf IsNumeric(ancienne) And IsNumeric(nouvelle) Then   ' comme la v3 : vide = 0
        ValeursDifferentes = (CDbl(ancienne) <> CDbl(nouvelle))
    Else
        ValeursDifferentes = (Trim$(CStr(ancienne)) <> Trim$(CStr(nouvelle)))
    End If
End Function

Private Function TexteEvolution(ByVal ancienne As Variant, ByVal nouvelle As Variant) As String
    Dim ecart As Double
    TexteEvolution = TexteSur(ancienne) & " " & ChrW(8594) & " " & TexteSur(nouvelle) & " ("
    If Not IsError(ancienne) And Not IsError(nouvelle) And IsNumeric(ancienne) And IsNumeric(nouvelle) Then
        ecart = CDbl(nouvelle) - CDbl(ancienne)
        TexteEvolution = TexteEvolution & IIf(ecart > 0, "+", "") & CStr(ecart) & ")"
    Else
        TexteEvolution = TexteEvolution & "MODIFIÉ)"
    End If
End Function

Private Function FormatPourcentage(ByVal valeur As Variant) As String
    If EstNombre(valeur) Then
        FormatPourcentage = Format$(CDbl(valeur), "0%")
    Else
        FormatPourcentage = TexteSur(valeur)
    End If
End Function


'====================================================================
'  SYNTHÈSE DES ÉVOLUTIONS
'====================================================================

Private Function Etape_Synthese() As String

    Dim wsA As Worksheet, wsS As Worksheet
    Dim aA As Variant, aX As Variant, aALAP As Variant, sortie() As Variant
    Dim derniere As Long, i As Long, n As Long, fin As Long
    Dim statutPopi As String

    Set wsA = Feuille(F_ANALYSE)
    derniere = FinColonnes(wsA, 1)
    If derniere < 3 Then Err.Raise vbObjectError + 6, , "Aucune donnée dans Analyse BOST."

    On Error Resume Next
    Set wsS = ThisWorkbook.Worksheets(F_SYNTHESE)
    On Error GoTo 0
    If wsS Is Nothing Then
        Set wsS = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsS.Name = F_SYNTHESE
    End If

    aA = LireColonne(wsA, 1, 3, derniere)
    aX = LireColonne(wsA, 24, 3, derniere)
    aALAP = wsA.Range("AL3:AP" & derniere).Value
    ReDim sortie(1 To UBound(aA, 1), 1 To 7)

    For i = 1 To UBound(aA, 1)
        statutPopi = Trim$(TexteSur(aALAP(i, 1)))
        If statutPopi = ST_AJOUTE Or statutPopi = ST_SUPPRIME Or statutPopi = ST_MODIFIE Then
            n = n + 1
            sortie(n, 1) = aA(i, 1)
            sortie(n, 2) = aX(i, 1)
            sortie(n, 3) = statutPopi
            sortie(n, 4) = aALAP(i, 2)
            sortie(n, 5) = aALAP(i, 3)
            sortie(n, 6) = aALAP(i, 4)
            sortie(n, 7) = aALAP(i, 5)
        End If
    Next i

    If wsS.AutoFilterMode Then wsS.AutoFilterMode = False
    wsS.Cells.UnMerge
    wsS.Cells.Clear

    With wsS.Range("A1:G1")
        .Merge
        .Value = "SYNTHÈSE DES ÉVOLUTIONS BOST"
        .Interior.Color = RGB(33, 92, 152)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 20
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsS.Rows(1).RowHeight = 35

    wsS.Range("A2:G2").Value = Array("Moteur", "POPI", "Statut", _
        "Évolution du nombre d’opérations liées aux POPIs", _
        "Évolution du nombre d’utilisations des POPIs", _
        "Évolution du taux d’annulation", _
        "Évolution du niveau d’industrialisation")
    With wsS.Range("A2:G2")
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = vbWhite
        .Interior.Color = RGB(77, 147, 217)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsS.Rows(2).RowHeight = 45

    If n = 0 Then
        With wsS.Range("A3:G3")
            .Merge
            .Value = "Aucune évolution détectée."
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
        End With
        fin = 3
    Else
        fin = n + 2
        wsS.Range("A3").Resize(n, 7).Value = sortie
        With wsS.Range("A3:G" & fin)
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Font.Size = 10
        End With
        With wsS.Range("A2:G" & fin).Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        ColorierStatuts wsS.Range("C3:C" & fin)
        wsS.Range("A2:G" & fin).AutoFilter
    End If

    wsS.Columns("A").ColumnWidth = 14
    wsS.Columns("B").ColumnWidth = 24
    wsS.Columns("C").ColumnWidth = 25
    wsS.Columns("D:E").ColumnWidth = 40
    wsS.Columns("F").ColumnWidth = 35
    wsS.Columns("G").ColumnWidth = 45

    FigerEnTetes wsS, 3

    Etape_Synthese = n & " évolution(s) copiée(s) dans '" & F_SYNTHESE & "'."

End Function

Private Sub FigerEnTetes(ByVal ws As Worksheet, ByVal premiereLigneDonnees As Long)
    Dim ecran As Boolean
    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = True
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = premiereLigneDonnees - 1
        .FreezePanes = True
    End With
    Application.ScreenUpdating = ecran
End Sub


'====================================================================
'  IMPORT D'UNE EXTRACTION BOST DANS Analyse BOST
'====================================================================

Public Sub Importer_Analyse_BOST()

    Dim wsAnalyse As Worksheet, wsDash As Worksheet, wsImport As Worksheet
    Dim wbImport As Workbook, fichier As Variant, derniereCellule As Range
    Dim derniereLigne As Long, derniereDash As Long, derniereAnalyse As Long, ancienneFin As Long
    Dim tableau As Variant, popis As Variant, indicateurs() As Variant
    Dim lignesDash As Object, cle As String, ligne As Long, i As Long
    Dim securite As Long, erreur As String

    fichier = Application.GetOpenFilename( _
        FileFilter:="Fichiers Excel (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", _
        Title:="Sélectionnez le fichier BOST à importer")
    If VarType(fichier) = vbBoolean Then Exit Sub
    If StrComp(CStr(fichier), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "Sélectionnez le fichier d'extraction BOST, pas TEMPO.", vbExclamation
        Exit Sub
    End If

    securite = Application.AutomationSecurity
    On Error GoTo GestionErreur
    ModeRapide
    Application.StatusBar = "Import BOST : ouverture du fichier..."

    Set wsAnalyse = Feuille(F_ANALYSE)
    Set wsDash = Feuille(F_DASH)

    Application.AutomationSecurity = 3   ' msoAutomationSecurityForceDisable
    Set wbImport = Workbooks.Open(CStr(fichier), UpdateLinks:=0, ReadOnly:=True)
    Application.AutomationSecurity = securite
    Set wsImport = wbImport.Worksheets(1)

    Set derniereCellule = DerniereCelluleRemplie(wsImport.Range("A:AD"), xlValues)
    If derniereCellule Is Nothing Or FinColonnes(wsImport, 24) < 2 Then
        erreur = "Aucun POPI trouvé en colonne X de l'extraction."
        GoTo Sortie
    End If
    derniereLigne = derniereCellule.Row
    If derniereLigne >= wsAnalyse.Rows.Count Then
        erreur = "Cette extraction est trop longue pour Analyse BOST."
        GoTo Sortie
    End If

    ' Index des POPI du Dashboard.
    Set lignesDash = NouveauDico(vbBinaryCompare)
    derniereDash = FinColonnes(wsDash, 1)
    If derniereDash >= 4 Then
        tableau = wsDash.Range("A4:G" & derniereDash).Value2
        For i = 1 To UBound(tableau, 1)
            cle = CleP(tableau(i, 1))
            If cle <> "" Then
                If Not lignesDash.Exists(cle) Then lignesDash.Add cle, i
            End If
        Next i
    End If

    ' Vider uniquement la zone utilisée (pas 1 million de lignes).
    If wsAnalyse.FilterMode Then wsAnalyse.ShowAllData
    Set derniereCellule = DerniereCelluleRemplie(wsAnalyse.Range("A:AS"), xlFormulas)
    If Not derniereCellule Is Nothing Then ancienneFin = derniereCellule.Row
    If ancienneFin >= 3 Then wsAnalyse.Range("A3:AS" & ancienneFin).ClearContents

    ' Copie valeurs + formats de nombre : préserve les textes type "0010".
    Application.StatusBar = "Import BOST : copie de " & derniereLigne - 1 & " ligne(s)..."
    wsImport.Range("A2:AD" & derniereLigne).Copy
    wsAnalyse.Range("A3").PasteSpecial xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False

    If FinColonnes(wsAnalyse, 24) < 3 Then
        erreur = "L'extraction importée ne contient aucun POPI en colonne X."
        GoTo Sortie
    End If

    derniereAnalyse = derniereLigne + 1
    popis = LireColonne(wsAnalyse, 24, 3, derniereAnalyse)
    ReDim indicateurs(1 To UBound(popis, 1), 1 To 5)       ' AE:AI (AH calculé après)
    For i = 1 To UBound(popis, 1)
        cle = CleP(popis(i, 1))
        If cle <> "" Then indicateurs(i, 5) = "Statut inconnu"
        If lignesDash.Exists(cle) Then
            ligne = lignesDash(cle)
            indicateurs(i, 1) = tableau(ligne, 3)
            indicateurs(i, 2) = tableau(ligne, 4)
            indicateurs(i, 3) = tableau(ligne, 5)
            If CleP(tableau(ligne, 7)) <> "" Then indicateurs(i, 5) = tableau(ligne, 7)
        End If
    Next i

    wsAnalyse.Range("AE3:AI" & derniereAnalyse).Value2 = indicateurs
    CalculerRetexAnalyse wsAnalyse, derniereAnalyse
    wsAnalyse.Range("AK3:AK" & derniereAnalyse).FormulaR1C1 = FormuleSupportAnalyse()

    erreur = ""
    ModeNormal
    Set derniereCellule = Nothing
    If Not wbImport Is Nothing Then wbImport.Close SaveChanges:=False
    MsgBox derniereAnalyse - 2 & " ligne(s) importée(s) dans Analyse BOST.", vbInformation, "Import BOST"
    Exit Sub

Sortie:
    On Error Resume Next
    If Not wbImport Is Nothing Then wbImport.Close SaveChanges:=False
    Application.AutomationSecurity = securite
    ModeNormal
    If erreur <> "" Then MsgBox erreur, vbExclamation, "Import BOST"
    Exit Sub

GestionErreur:
    erreur = "Import BOST : " & Err.Description
    Resume Sortie

End Sub


'====================================================================
'  ARCHIVAGE Analyse BOST -> Historique BOST (AT = date d'archivage)
'====================================================================

Public Sub Archiver_Analyse_BOST()

    Dim analyse As Worksheet, historique As Worksheet
    Dim derniereCellule As Range, plageArchive As Range
    Dim derniereLigne As Long, destination As Long, nbLignes As Long, i As Long
    Dim valeurs As Variant, dateArchive As Double
    Dim ecritureFaite As Boolean, donneesEffacees As Boolean, erreur As String

    Set analyse = Feuille(F_ANALYSE)
    Set historique = Feuille(F_HISTO)

    Set derniereCellule = DerniereCelluleRemplie(analyse.Range("A:AS"), xlFormulas)
    If derniereCellule Is Nothing Then Exit Sub
    derniereLigne = derniereCellule.Row
    If derniereLigne < 3 Then
        MsgBox "Aucune donnée à archiver dans Analyse BOST.", vbInformation
        Exit Sub
    End If

    nbLignes = derniereLigne - 2
    If MsgBox("Archiver " & nbLignes & " ligne(s) dans Historique BOST ?", _
              vbYesNo + vbQuestion, "Archiver les BOST") <> vbYes Then Exit Sub

    destination = FinColonnes(historique, 1, 24) + 1
    If destination + nbLignes - 1 > historique.Rows.Count Then
        MsgBox "L'espace disponible dans Historique BOST est insuffisant.", vbExclamation
        Exit Sub
    End If

    On Error GoTo GestionErreur
    ModeRapide
    If analyse.FilterMode Then analyse.ShowAllData

    analyse.Range("AK3:AK" & derniereLigne).Calculate
    valeurs = analyse.Range("A3:AT" & derniereLigne).Value2
    dateArchive = CDbl(Now)
    For i = 1 To nbLignes
        valeurs(i, 46) = dateArchive
    Next i

    Set plageArchive = historique.Cells(destination, 1).Resize(nbLignes, 46)
    plageArchive.Columns(46).NumberFormat = "dd/mm/yyyy hh:mm"
    plageArchive.Value2 = valeurs
    ecritureFaite = True

    analyse.Range("A3:AS" & derniereLigne).ClearContents
    donneesEffacees = True

    If Not historique.FilterMode Then
        If historique.AutoFilterMode Then historique.AutoFilterMode = False
        historique.Range("A1:AT" & destination + nbLignes - 1).AutoFilter
    End If

    ModeNormal
    MsgBox nbLignes & " ligne(s) archivée(s).", vbInformation, "Archivage BOST"
    Exit Sub

GestionErreur:
    If donneesEffacees Then
        erreur = "Les lignes sont archivées. Actualisation du filtre : " & Err.Description
    Else
        erreur = "Archivage BOST annulé : " & Err.Description
        If ecritureFaite Then
            On Error Resume Next
            plageArchive.ClearContents
        End If
    End If
    ModeNormal
    MsgBox erreur, vbExclamation, "Archivage BOST"

End Sub


'====================================================================
'  RETEX automatique (AH) + liste déroulante et couleurs
'====================================================================

Private Sub CalculerRetexAnalyse(ByVal ws As Worksheet, ByVal derniereLigne As Long)
    Dim donnees As Variant, resultats() As Variant, i As Long
    If derniereLigne < 3 Then Exit Sub
    donnees = ws.Range("AE3:AG" & derniereLigne).Value2
    ReDim resultats(1 To UBound(donnees, 1), 1 To 1)
    For i = 1 To UBound(donnees, 1)
        resultats(i, 1) = StatutRetexAuto(donnees(i, 1), donnees(i, 2), donnees(i, 3))
    Next i
    ws.Range("AH3:AH" & derniereLigne).Value2 = resultats
    ConfigurerRetexAnalyse ws, derniereLigne
End Sub

Private Function StatutRetexAuto(ByVal operations As Variant, ByVal utilisations As Variant, _
                                 ByVal annulation As Variant) As String
    StatutRetexAuto = "RETEX défavorable"
    If EstNombre(operations) And EstNombre(utilisations) And EstNombre(annulation) Then
        If CDbl(operations) >= 2 And CDbl(utilisations) >= 20 And CDbl(annulation) <= 0.25 Then
            StatutRetexAuto = "RETEX favorable"
        End If
    End If
End Function

Private Sub ConfigurerRetexAnalyse(ByVal ws As Worksheet, ByVal derniereLigne As Long)
    Dim plage As Range
    With ws.Range("AH3:AH" & ws.Rows.Count)
        .Validation.Delete
        .FormatConditions.Delete
    End With
    If derniereLigne < 3 Then Exit Sub
    Set plage = ws.Range("AH3:AH" & derniereLigne)
    With plage.Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="RETEX favorable" & Application.International(xlListSeparator) & "RETEX défavorable"
        .IgnoreBlank = False
        .InCellDropdown = True
        .ShowError = True
        .ErrorTitle = "Surclassement RETEX"
        .ErrorMessage = "Sélectionnez RETEX favorable ou RETEX défavorable."
    End With
    AjouterRegle plage, "RETEX favorable", RGB(146, 208, 80)
    AjouterRegle plage, "RETEX défavorable", RGB(255, 0, 0)
End Sub

Private Function FormuleSupportAnalyse() As String
    FormuleSupportAnalyse = _
        "=IF(RC[-13]="""","""",LET(avis,TRIM(SUBSTITUTE(RC[-1],CHAR(160),"" "")),niveau,LOWER(T" & _
        "RIM(SUBSTITUTE(IF(avis<>"""",RC[-1],RC[-2]),CHAR(160),"" ""))),favorable,UPPER(TRIM(" & _
        "SUBSTITUTE(RC[-3],CHAR(160),"" "")))=""RETEX FAVORABLE"",gris,LEFT(niveau,4)=""gris""," & _
        "blocage,OR(niveau="""",niveau=""statut inconnu"",LEFT(niveau,4)=""noir"",LEFT(niveau,5" & _
        ")=""rouge""),orange,OR(LEFT(niveau,6)=""orange"",niveau=""non trouvé""),vert,LEFT(nive" & _
        "au,4)=""vert"",IF(favorable,IFS(gris,Feuil1!R27C6,blocage,Feuil1!R28C6,orange,Feui" & _
        "l1!R29C6,TRUE,Feuil1!R33C6),IFS(RC[-6]<=1,Feuil1!R26C6,gris,Feuil1!R27C6,blocage" & _
        ",Feuil1!R28C6,AND(orange,RC[-5]>=21,RC[-4]<26%),Feuil1!R29C6,AND(orange,RC[-4]>=" & _
        "26%),Feuil1!R30C6,AND(vert,OR(RC[-5]<21,RC[-4]>=26%)),Feuil1!R31C6,TRUE,Feuil1!R" & _
        "33C6))))"
End Function


'====================================================================
'  EXTRACTION INDUS (POPI Noir / Rouge / Statut inconnu / Non trouvé)
'  Repris de la v3 (déjà optimisé), état Excel centralisé.
'====================================================================

Public Sub Generer_Extraction_INDUS()

    Static enCours As Boolean
    Dim source As Worksheet, destination As Worksheet, listes As Worksheet
    Dim extraction As Workbook, fichier As Variant, liens As Variant
    Dim donnees As Variant, resultats() As Variant, valeur As Variant
    Dim colonnes As Variant, positions As Variant, lignes() As Long
    Dim derniereLigne As Long, nbLignes As Long, i As Long, j As Long
    Dim colonneListe As Long, hauteurBase As Double, hauteur As Variant, hauteurUniforme As Variant
    Dim enregistre As Boolean, zoomSource As Variant, quadrillageSource As Boolean
    Dim erreur As String, etape As String

    If enCours Then Exit Sub
    enCours = True
    On Error GoTo GestionErreur

    etape = "Préparation des POPI"
    Set source = Feuille(F_ANALYSE)
    zoomSource = ThisWorkbook.Windows(1).Zoom
    quadrillageSource = ThisWorkbook.Windows(1).DisplayGridlines
    derniereLigne = FinColonnes(source, 24)
    If derniereLigne < 3 Then
        MsgBox "Aucun POPI à extraire dans Analyse BOST.", vbInformation
        GoTo Sortie
    End If

    donnees = source.Range("X3:AS" & derniereLigne).Value2
    ReDim lignes(1 To UBound(donnees, 1))
    For i = 1 To UBound(donnees, 1)
        If INDUS_Texte(donnees(i, 1)) <> "" Then
            If INDUS_NiveauAExtraire(donnees(i, 12)) Then
                nbLignes = nbLignes + 1
                lignes(nbLignes) = i + 2
            End If
        End If
    Next i
    If nbLignes = 0 Then
        MsgBox "Aucun POPI Noir, Rouge, Statut inconnu ou Non trouvé à extraire.", vbInformation
        GoTo Sortie
    End If

    colonnes = Array(24, 25, 35, 36, 43, 45)   ' X, Y, AI, AJ, AQ, AS
    positions = Array(1, 2, 12, 13, 20, 22)    ' positions dans X:AS
    ReDim resultats(1 To nbLignes, 1 To 6)
    For i = 1 To nbLignes
        For j = 0 To 5
            valeur = donnees(lignes(i) - 2, positions(j))
            If VarType(valeur) = vbString Then
                resultats(i, j + 1) = "'" & CStr(valeur)
            Else
                resultats(i, j + 1) = valeur
            End If
        Next j
    Next i

    etape = "Choix du fichier à enregistrer"
    fichier = Application.GetSaveAsFilename( _
        InitialFileName:="Extraction_INDUS_" & Format$(Date, "yyyy-mm-dd") & ".xlsx", _
        FileFilter:="Classeur Excel (*.xlsx),*.xlsx", _
        Title:="Enregistrer l'extraction INDUS")
    If VarType(fichier) = vbBoolean Then GoTo Sortie
    If LCase$(Right$(CStr(fichier), 5)) <> ".xlsx" Then fichier = CStr(fichier) & ".xlsx"

    ModeRapide
    Application.StatusBar = "Extraction INDUS : création de " & nbLignes & " ligne(s)..."
    DoEvents

    etape = "Création du classeur XLSX"
    Set extraction = Workbooks.Add(xlWBATWorksheet)
    INDUS_CopierTheme ThisWorkbook, extraction
    With extraction.Styles("Normal").Font
        .ThemeFont = xlThemeFontNone
        .Name = ThisWorkbook.Styles("Normal").Font.Name
        .Size = ThisWorkbook.Styles("Normal").Font.Size
    End With
    Set destination = extraction.Worksheets(1)
    destination.Name = "Extraction INDUS"
    Set listes = extraction.Worksheets.Add(After:=destination)
    listes.Name = "Listes INDUS"

    etape = "Présentation TEMPO et couleurs"
    For j = 0 To 5
        INDUS_CopierFormat source.Cells(2, colonnes(j)), destination.Cells(1, j + 1)
        destination.Cells(1, j + 1).Value2 = source.Cells(2, colonnes(j)).Value2
        INDUS_CopierFormat source.Cells(3, colonnes(j)), destination.Cells(2, j + 1).Resize(nbLignes, 1)
        destination.Columns(j + 1).ColumnWidth = source.Columns(colonnes(j)).ColumnWidth
    Next j
    Application.CutCopyMode = False

    etape = "Écriture des POPI"
    destination.Range("A2").Resize(nbLignes, 6).Value2 = resultats
    destination.Rows(1).RowHeight = source.Rows(2).RowHeight
    hauteurBase = source.StandardHeight
    hauteurUniforme = source.Rows("3:" & derniereLigne).RowHeight
    If Not IsNull(hauteurUniforme) Then
        If CDbl(hauteurUniforme) > 0 Then hauteurBase = CDbl(hauteurUniforme)
    End If
    destination.Range("A2:F" & nbLignes + 1).RowHeight = hauteurBase
    If IsNull(hauteurUniforme) Then
        For i = 1 To nbLignes
            hauteur = source.Rows(lignes(i)).RowHeight
            If Not IsNull(hauteur) Then
                If CDbl(hauteur) > 0 And CDbl(hauteur) <> hauteurBase Then
                    destination.Rows(i + 1).RowHeight = CDbl(hauteur)
                End If
            End If
        Next i
    End If

    destination.Range("A1:F" & nbLignes + 1).Validation.Delete
    For j = 0 To 5
        etape = "Liste déroulante : " & CStr(source.Cells(2, colonnes(j)).Value2)
        INDUS_CopierListe source.Cells(3, colonnes(j)), destination.Cells(2, j + 1).Resize(nbLignes, 1), _
                          listes, colonneListe
    Next j

    etape = "Filtres et affichage"
    destination.Range("A1:F" & nbLignes + 1).AutoFilter
    Application.ScreenUpdating = True
    destination.Activate
    With extraction.Windows(1)
        .SplitColumn = 0
        .SplitRow = 1
        .FreezePanes = True
        If IsNumeric(zoomSource) Then .Zoom = zoomSource
        .DisplayGridlines = quadrillageSource
    End With
    Application.ScreenUpdating = False
    listes.Visible = xlSheetHidden
    destination.Range("A1").Select

    etape = "Vérification de l'autonomie du fichier"
    liens = extraction.LinkSources(xlExcelLinks)
    If Not IsEmpty(liens) Then Err.Raise vbObjectError + 2101, , "L'extraction contient un lien externe inattendu."
    extraction.CheckCompatibility = False

    etape = "Enregistrement du fichier XLSX"
    Application.StatusBar = "Extraction INDUS : enregistrement..."
    extraction.SaveAs Filename:=CStr(fichier), FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
    enregistre = True
    MsgBox nbLignes & " ligne(s) extraite(s). Le fichier XLSX est enregistré et ouvert.", _
           vbInformation, "Extraction INDUS"

Sortie:
    On Error Resume Next
    Application.CutCopyMode = False
    If Not extraction Is Nothing Then
        If Not enregistre Then extraction.Close SaveChanges:=False
    End If
    ModeNormal
    enCours = False
    On Error GoTo 0
    If erreur <> "" Then MsgBox erreur, vbExclamation, "Extraction INDUS"
    Exit Sub

GestionErreur:
    erreur = "L'extraction INDUS n'a pas été enregistrée." & vbCrLf & _
             "Étape : " & etape & vbCrLf & _
             "Erreur " & Err.Number & " : " & Err.Description
    Resume Sortie

End Sub

Private Sub INDUS_CopierFormat(ByVal source As Range, ByVal cible As Range)
    Dim police As Variant
    source.Copy
    cible.PasteSpecial Paste:=xlPasteFormats
    If source.FormatConditions.Count > 0 Then
        If cible.Cells(1, 1).FormatConditions.Count < source.FormatConditions.Count Then
            Err.Raise vbObjectError + 2104, , "Les règles de couleur n'ont pas été copiées pour " & _
                      source.Address(False, False)
        End If
    End If
    police = source.Font.Name
    If VarType(police) = vbString Then
        cible.Font.ThemeFont = xlThemeFontNone
        cible.Font.Name = CStr(police)
    End If
End Sub

Private Function INDUS_Texte(ByVal valeur As Variant) As String
    If IsError(valeur) Or IsNull(valeur) Or IsEmpty(valeur) Then Exit Function
    INDUS_Texte = LCase$(Trim$(Replace(CStr(valeur), ChrW(160), " ")))
    Do While InStr(INDUS_Texte, "  ") > 0
        INDUS_Texte = Replace(INDUS_Texte, "  ", " ")
    Loop
End Function

Private Function INDUS_NiveauAExtraire(ByVal valeur As Variant) As Boolean
    Dim niveau As String
    niveau = INDUS_Texte(valeur)
    INDUS_NiveauAExtraire = Left$(niveau, 4) = "noir" Or Left$(niveau, 5) = "rouge" _
                         Or niveau = "statut inconnu" Or niveau = "non trouvé"
End Function

Private Sub INDUS_CopierTheme(ByVal source As Workbook, ByVal cible As Workbook)
    Dim i As Long
    For i = 1 To 12
        cible.Theme.ThemeColorScheme.Colors(i).RGB = source.Theme.ThemeColorScheme.Colors(i).RGB
    Next i
End Sub

Private Sub INDUS_CopierListe(ByVal source As Range, ByVal cible As Range, _
                              ByVal listes As Worksheet, ByRef colonne As Long)

    Dim typeListe As Long, formule As String, separateur As String
    Dim plage As Range, cellule As Range, options As Variant, v As Variant
    Dim compteur As Long, nom As String, reference As String

    On Error Resume Next
    typeListe = source.Validation.Type
    On Error GoTo 0
    If typeListe <> xlValidateList Then Exit Sub
    formule = source.Validation.Formula1
    colonne = colonne + 1
    listes.Cells(1, colonne).Value2 = source.Worksheet.Cells(2, source.Column).Value2

    If Left$(formule, 1) = "=" Then
        On Error Resume Next
        Set plage = source.Worksheet.Evaluate(formule)
        On Error GoTo 0
        If plage Is Nothing Then Err.Raise vbObjectError + 2102, , "Liste de référence introuvable : " & formule
        For Each cellule In plage.Cells
            compteur = compteur + 1
            listes.Cells(compteur + 1, colonne).NumberFormat = "@"
            listes.Cells(compteur + 1, colonne).Value2 = cellule.Value2
        Next cellule
    Else
        separateur = Application.International(xlListSeparator)
        If InStr(formule, separateur) = 0 And InStr(formule, ",") > 0 Then separateur = ","
        options = Split(formule, separateur)
        For Each v In options
            compteur = compteur + 1
            listes.Cells(compteur + 1, colonne).NumberFormat = "@"
            listes.Cells(compteur + 1, colonne).Value2 = CStr(v)
        Next v
    End If
    If compteur = 0 Then Err.Raise vbObjectError + 2103, , "Une liste de sélection est vide."

    nom = "_INDUS_Liste_" & colonne
    reference = "='" & Replace(listes.Name, "'", "''") & "'!" & _
                listes.Cells(2, colonne).Resize(compteur, 1).Address(True, True, xlA1)
    listes.Parent.Names.Add Name:=nom, RefersTo:=reference
    With cible.Validation
        .Add Type:=xlValidateList, AlertStyle:=source.Validation.AlertStyle, Formula1:="=" & nom
        .IgnoreBlank = source.Validation.IgnoreBlank
        .InCellDropdown = source.Validation.InCellDropdown
        .ShowInput = source.Validation.ShowInput
        .ShowError = source.Validation.ShowError
        .InputTitle = source.Validation.InputTitle
        .InputMessage = source.Validation.InputMessage
        .ErrorTitle = source.Validation.ErrorTitle
        .ErrorMessage = source.Validation.ErrorMessage
    End With

End Sub


'====================================================================
'  OPTIMISATION PONCTUELLE DU CLASSEUR
'  1. Calcul complet forcé désactivé (chaque saisie recalculait tout).
'  2. Ops annulées : suppression des MFC mortes (=ok jamais présent,
'     #REF!) : ~1 400 règles fragmentées.
'  3. Suppression des lignes / colonnes vides mais formatées en bas des
'     feuilles (Ops annulées allait jusqu'à la ligne 1 046 759).
'====================================================================

Public Sub Optimiser_Classeur()

    Dim ws As Worksheet, wsOps As Worksheet, rapport As String
    Dim nbRegles As Long, nbOk As Double, finUtilisee As Long, finReelle As Long
    Dim derniereCellule As Range

    If MsgBox("Optimiser le classeur ?" & vbCrLf & vbCrLf & _
              "- désactive le recalcul complet forcé" & vbCrLf & _
              "- supprime les mises en forme conditionnelles inutiles de Ops annulées" & vbCrLf & _
              "- supprime les lignes vides formatées en bas des feuilles" & vbCrLf & vbCrLf & _
              "Faites une copie du fichier avant.", vbYesNo + vbQuestion, "Optimiser TEMPO") <> vbYes Then Exit Sub

    On Error GoTo Erreur
    ModeRapide

    If ThisWorkbook.ForceFullCalculation Then
        ThisWorkbook.ForceFullCalculation = False
        rapport = rapport & "- Recalcul complet forcé désactivé." & vbCrLf
    End If

    Set wsOps = Feuille(F_OPS)
    nbRegles = wsOps.Cells.FormatConditions.Count
    nbOk = Application.WorksheetFunction.CountIf(wsOps.Range("Q:V"), "ok")
    If nbRegles > 0 And nbOk = 0 Then
        wsOps.Cells.FormatConditions.Delete
        rapport = rapport & "- Ops annulées : " & nbRegles & " règle(s) de MFC supprimée(s) (aucun ""ok"" présent)." & vbCrLf
    ElseIf nbOk > 0 Then
        rapport = rapport & "- Ops annulées : MFC conservées (des ""ok"" existent)." & vbCrLf
    End If

    For Each ws In ThisWorkbook.Worksheets
        Set derniereCellule = DerniereCelluleRemplie(ws.Cells, xlFormulas)
        If Not derniereCellule Is Nothing Then
            finReelle = derniereCellule.Row
            finReelle = Application.Max(finReelle, FinFormes(ws))
            finUtilisee = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
            If finUtilisee > finReelle + 1000 And ws.ListObjects.Count = 0 Then
                ws.Rows(finReelle + 1 & ":" & finUtilisee).Delete
                rapport = rapport & "- " & ws.Name & " : lignes " & finReelle + 1 & " à " & finUtilisee & " supprimées." & vbCrLf
            ElseIf finUtilisee > finReelle + 1000 Then
                ' Feuille avec tableau : on ne supprime que ce qui est sous le dernier tableau.
                finReelle = Application.Max(finReelle, FinTableaux(ws))
                If finUtilisee > finReelle + 1000 Then
                    ws.Rows(finReelle + 1 & ":" & finUtilisee).Delete
                    rapport = rapport & "- " & ws.Name & " : lignes " & finReelle + 1 & " à " & finUtilisee & " supprimées." & vbCrLf
                End If
            End If
        End If
    Next ws

    ModeNormal
    If rapport = "" Then rapport = "Rien à optimiser."
    MsgBox rapport & vbCrLf & "Enregistrez le fichier pour réduire sa taille.", vbInformation, "Optimiser TEMPO"
    Exit Sub

Erreur:
    ModeNormal
    MsgBox "Optimisation interrompue : " & Err.Description & vbCrLf & vbCrLf & rapport, vbExclamation, "Optimiser TEMPO"

End Sub

Private Function FinFormes(ByVal ws As Worksheet) As Long
    Dim shp As Shape
    On Error Resume Next
    For Each shp In ws.Shapes
        If shp.BottomRightCell.Row > FinFormes Then FinFormes = shp.BottomRightCell.Row
    Next shp
End Function

Private Function FinTableaux(ByVal ws As Worksheet) As Long
    Dim lo As ListObject, fin As Long
    For Each lo In ws.ListObjects
        fin = lo.Range.Row + lo.Range.Rows.Count - 1
        If fin > FinTableaux Then FinTableaux = fin
    Next lo
End Function


'====================================================================
'  INSTALLATION : rebranche les boutons sur mTEMPO et, si l'accès au
'  projet VBA est autorisé, vide l'ancien code (ThisWorkbook, Feuil2,
'  Feuil8, Feuil10).
'====================================================================

Public Sub Installer_TEMPO_v4()

    Dim ws As Worksheet, shp As Shape, action As String, nomMacro As String
    Dim nbBoutons As Long, rapport As String, composant As Variant, nbModules As Long

    For Each ws In ThisWorkbook.Worksheets
        For Each shp In ws.Shapes
            action = ""
            On Error Resume Next
            action = shp.OnAction
            On Error GoTo 0
            If Len(action) > 0 Then
                nomMacro = Mid$(action, InStrRev(action, "!") + 1)
                nomMacro = Mid$(nomMacro, InStrRev(nomMacro, ".") + 1)
                If EstMacroTempo(nomMacro) Then
                    shp.OnAction = "mTEMPO." & nomMacro
                    nbBoutons = nbBoutons + 1
                End If
            End If
        Next shp
    Next ws
    rapport = nbBoutons & " bouton(s) rebranché(s) sur mTEMPO." & vbCrLf

    On Error Resume Next
    For Each composant In Array("ThisWorkbook", "Feuil2", "Feuil8", "Feuil10")
        With ThisWorkbook.VBProject.VBComponents(CStr(composant)).CodeModule
            If Err.Number = 0 Then
                If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines: nbModules = nbModules + 1
            End If
        End With
        If Err.Number <> 0 Then Exit For
    Next composant
    If Err.Number <> 0 Then
        rapport = rapport & vbCrLf & "Ancien code NON supprimé (accès au projet VBA refusé)." & vbCrLf & _
                  "Videz à la main les modules ThisWorkbook, Feuil2 (BASE CENTRALE), " & _
                  "Feuil8 (NIVEAU INDUS) et Feuil10 (Analyse BOST)."
    Else
        rapport = rapport & nbModules & " ancien(s) module(s) vidé(s)."
    End If
    Err.Clear
    On Error GoTo 0

    MsgBox rapport, vbInformation, "Installation TEMPO v4"

End Sub

Private Function EstMacroTempo(ByVal nom As String) As Boolean
    Select Case nom
        Case "Actualiser_Tout", "Pipeline_Complet", "Actualiser_Base_Central", _
             "ExtraireOperationsBaseCentralToF2", "CheckMatch_BaseCentral_OpsAnnulees", _
             "Calcul_Complet_Rapide", "Actualiser_Niveau_Indus_DashBoard", _
             "Actualiser_Surclassements_Dashboard", "Importer_Analyse_BOST", _
             "Archiver_Analyse_BOST", "Analyser_Evolution_BOST", "Extraire_Evolutions", _
             "Generer_Extraction_INDUS"
            EstMacroTempo = True
    End Select
End Function


'====================================================================
'  OUTILS
'====================================================================

Private Function Feuille(ByVal nom As String) As Worksheet
    On Error Resume Next
    Set Feuille = ThisWorkbook.Worksheets(nom)
    On Error GoTo 0
    If Feuille Is Nothing Then
        Err.Raise vbObjectError + 1000, "TEMPO", "La feuille '" & nom & "' est introuvable."
    End If
End Function

Private Function FeuilleCles() As Worksheet
    On Error Resume Next
    Set FeuilleCles = ThisWorkbook.Worksheets(F_CLES)
    On Error GoTo 0
    If FeuilleCles Is Nothing Then
        Set FeuilleCles = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        FeuilleCles.Name = F_CLES
        FeuilleCles.Range("A1").Value = "CLE_BOST"
    End If
    If FeuilleCles.Visible <> xlSheetVeryHidden Then FeuilleCles.Visible = xlSheetVeryHidden
End Function

Private Function NouveauDico(ByVal comparaison As VbCompareMethod) As Object
    Set NouveauDico = CreateObject("Scripting.Dictionary")
    NouveauDico.CompareMode = comparaison
End Function

' Dernière ligne non vide sur une ou plusieurs colonnes (numéros).
Private Function FinColonnes(ByVal ws As Worksheet, ParamArray colonnes() As Variant) As Long
    Dim c As Variant, r As Long
    For Each c In colonnes
        r = ws.Cells(ws.Rows.Count, CLng(c)).End(xlUp).Row
        If r > FinColonnes Then FinColonnes = r
    Next c
End Function

Private Function DerniereLigneBase(ByVal ws As Worksheet) As Long
    DerniereLigneBase = FinColonnes(ws, 1, 2, 3, 4)
End Function

Private Function DerniereCelluleRemplie(ByVal plage As Range, ByVal regarderDans As XlFindLookIn) As Range
    Set DerniereCelluleRemplie = plage.Find(What:="*", LookIn:=regarderDans, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious, SearchFormat:=False)
End Function

' Une colonne en tableau 2D (1 To n, 1 To 1), même pour une seule ligne.
' brut = True : Value2 (dates en nombres), sinon Value.
Private Function LireColonne(ByVal ws As Worksheet, ByVal col As Long, _
                             ByVal ligneDebut As Long, ByVal ligneFin As Long, _
                             Optional ByVal brut As Boolean = False) As Variant
    Dim plage As Range, t(1 To 1, 1 To 1) As Variant
    Set plage = ws.Range(ws.Cells(ligneDebut, col), ws.Cells(ligneFin, col))
    If ligneFin = ligneDebut Then
        If brut Then t(1, 1) = plage.Value2 Else t(1, 1) = plage.Value
        LireColonne = t
    ElseIf brut Then
        LireColonne = plage.Value2
    Else
        LireColonne = plage.Value
    End If
End Function

' Clé POPI : majuscules, espaces insécables neutralisés.
Private Function CleP(ByVal valeur As Variant) As String
    If IsError(valeur) Or IsNull(valeur) Or IsEmpty(valeur) Then Exit Function
    CleP = UCase$(Trim$(Replace(CStr(valeur), ChrW(160), " ")))
End Function

' Normalisation historique (identique à la v3 : ne pas modifier, les
' clés déjà stockées en dépendent).
Private Function Normal(ByVal valeur As Variant) As String
    If IsError(valeur) Or IsEmpty(valeur) Or IsNull(valeur) Then Exit Function
    Normal = UCase$(Trim$(CStr(valeur)))
End Function

Private Function CleBost(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant, ByVal d As Variant) As String
    If IsError(a) Or IsError(b) Or IsError(c) Or IsError(d) Then Exit Function
    CleBost = UCase$(Trim$(CStr(a))) & "|" & UCase$(Trim$(CStr(b))) & "|" & _
              UCase$(Trim$(CStr(c))) & "|" & UCase$(Trim$(CStr(d)))
End Function

Private Function CleOps(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant) As String
    If IsError(a) Or IsError(b) Or IsError(c) Then Exit Function
    CleOps = UCase$(Trim$(CStr(a))) & "|" & UCase$(Trim$(CStr(b))) & "|" & UCase$(Trim$(CStr(c)))
End Function

Private Function Statut(ByVal valeur As Variant) As String
    If IsError(valeur) Then Exit Function
    Statut = UCase$(Trim$(CStr(valeur)))
End Function

Private Function TexteSur(ByVal valeur As Variant) As String
    If IsError(valeur) Or IsNull(valeur) Or IsEmpty(valeur) Then Exit Function
    TexteSur = CStr(valeur)
End Function

Private Function EstNombre(ByVal valeur As Variant) As Boolean
    If IsError(valeur) Or IsNull(valeur) Or IsEmpty(valeur) Then Exit Function
    If Len(Trim$(CStr(valeur))) = 0 Then Exit Function
    EstNombre = IsNumeric(valeur) And VarType(valeur) <> vbBoolean
End Function
