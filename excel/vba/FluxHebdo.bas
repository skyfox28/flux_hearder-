Attribute VB_Name = "FluxHebdo"
' Flux Hebdo : macros du classeur Power Query
'  - ToutActualiser : relit les extractions VL06O et LIKP (dossiers SharePoint synchronisés) et le collage affrètement,
'                     attend la fin de toutes les requêtes puis affiche l'état des sources
'  - CollerAffretement : efface l'ancien collage, colle le presse-papiers (lignes copiées dans Access) en haut de la zone, puis actualise
'  - EffacerCollageAffretement : vide la zone de collage et remet les en-têtes de l'export complet
Option Explicit

Private Const FEUILLE_COLLAGE As String = "Collage affrètement"
Private Const PLAGE_COLLAGE As String = "rAffretement"   ' nom défini : en-têtes + lignes collées

Private Function ZoneCollage() As Range
    Set ZoneCollage = ThisWorkbook.Names(PLAGE_COLLAGE).RefersToRange
End Function

Public Sub ToutActualiser()
    Dim cn As WorkbookConnection, t As Double
    On Error GoTo Erreur
    t = Timer
    Application.StatusBar = "Flux Hebdo : lecture des extractions VL06O, LIKP et de l'affrètement..."
    Application.Cursor = xlWait
    ' Actualisation au premier plan : la macro attend la fin de chaque requête
    For Each cn In ThisWorkbook.Connections
        If cn.Type = xlConnectionTypeOLEDB Then cn.OLEDBConnection.BackgroundQuery = False
    Next cn
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    Application.Calculate
    Application.Cursor = xlDefault
    Application.StatusBar = False
    ThisWorkbook.Worksheets("Tableau de bord").Activate
    MsgBox EtatSources() & vbLf & "Durée : " & Format(Timer - t, "0") & " s", vbInformation, "Flux Hebdo : actualisation terminée"
    Exit Sub
Erreur:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    MsgBox "L'actualisation s'est arrêtée :" & vbLf & Err.Description & vbLf & vbLf & _
        "Vérifiez les dossiers VL06O et LIKP dans la feuille Paramètres (bloc État des sources)," & vbLf & _
        "et l'option « Ignorer les niveaux de confidentialité » (onglet Mode d'emploi, étape 3).", _
        vbExclamation, "Flux Hebdo"
End Sub

Public Sub CollerAffretement()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(FEUILLE_COLLAGE)
    If Application.ClipboardFormats(1) = -1 Then
        MsgBox "Le presse-papiers est vide." & vbLf & vbLf & _
            "Dans Access : ouvrez l'export de la base affrètement, sélectionnez tout (coin en haut à gauche), Ctrl+C," & vbLf & _
            "puis cliquez à nouveau sur ce bouton.", vbExclamation, "Flux Hebdo"
        Exit Sub
    End If
    Application.ScreenUpdating = False
    ws.Activate
    ZoneCollage.ClearContents
    ZoneCollage.Cells(1, 1).Select
    On Error GoTo Erreur
    ws.Paste
    On Error GoTo 0
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    ToutActualiser
    Exit Sub
Erreur:
    Application.ScreenUpdating = True
    RemettreEntetes ws
    MsgBox "Le collage a échoué : " & Err.Description & vbLf & _
        "Copiez les lignes dans Access (Ctrl+C) puis recommencez.", vbExclamation, "Flux Hebdo"
End Sub

Public Sub EffacerCollageAffretement()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(FEUILLE_COLLAGE)
    ZoneCollage.ClearContents
    RemettreEntetes ws
    ws.Activate
    ZoneCollage.Cells(1, 1).Select
End Sub

Private Sub RemettreEntetes(ws As Worksheet)
    ZoneCollage.Rows(1).Resize(1, 22).Value = Array("affret", "Prep", "Code Depot", "Liv", "Date enlevement", "code transporteur", _
        "Nom transporteur", "CodeClient", "nom", "ville", "rue", "rue 4", "cp", "NbPalettes_Ent", "NbCouches_Ent", _
        "NbColis_Detail", "NbCartons_PK", "poids taxable", "Pds brut", "blocs", "Palettes", "commentaires")
End Sub

Private Function EtatSources() As String
    Dim lo As ListObject, r As ListRow, s As String
    On Error Resume Next
    Set lo = ThisWorkbook.Worksheets("Paramètres").ListObjects("Sources")
    If lo Is Nothing Then Exit Function
    For Each r In lo.ListRows
        s = s & r.Range.Cells(1, 1).Value & " : "
        If r.Range.Cells(1, 3).Value <> "" Then s = s & r.Range.Cells(1, 3).Value & " - "
        s = s & r.Range.Cells(1, 6).Value & vbLf
    Next r
    EtatSources = s
End Function
