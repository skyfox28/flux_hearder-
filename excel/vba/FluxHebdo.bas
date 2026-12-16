Attribute VB_Name = "FluxHebdo"
' Flux Hebdo : macros du classeur Power Query
'  - ToutActualiser : installe (ou met à jour) les requêtes Power Query à partir de la feuille cachée « _M »,
'                     crée leurs tableaux si besoin, ignore les niveaux de confidentialité, puis relit les extractions
'                     VL06O et LIKP (dossiers SharePoint synchronisés) et le collage affrètement.
'                     Affiche le résultat de chaque requête et le fichier lu pour chaque source.
'  - CollerAffretement : efface l'ancien collage, colle le presse-papiers (lignes copiées dans Access), puis actualise
'  - EffacerCollageAffretement : vide la zone de collage et remet les en-têtes de l'export complet
Option Explicit

Private Const FEUILLE_COLLAGE As String = "Collage affrètement"
Private Const FEUILLE_M As String = "_M"              ' A : nom, B : code M, C : feuille de chargement, D : cellule
Private Const PLAGE_COLLAGE As String = "rAffretement" ' nom défini : en-têtes + lignes collées

Public Sub ToutActualiser()
    Dim t As Double, rapport As String, calc As Long
    On Error GoTo Erreur
    t = Timer
    calc = Application.Calculation
    ' pas de recalcul des formules du tableau de bord entre chaque requête : un seul recalcul à la fin
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "Flux Hebdo : installation des requêtes..."
    ' équivalent de « Ignorer les niveaux de confidentialité » pour ce classeur
    On Error Resume Next
    ThisWorkbook.Queries.FastCombine = True
    On Error GoTo Erreur
    InstallerRequetes
    Application.StatusBar = "Flux Hebdo : lecture des extractions VL06O, LIKP et de l'affrètement..."
    rapport = ActualiserTableaux()
    Application.Calculation = calc
    Application.Calculate
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False
    ThisWorkbook.Worksheets("Tableau de bord").Activate
    MsgBox rapport & vbLf & EtatSources() & vbLf & "Durée : " & Format(Timer - t, "0") & " s", _
        IIf(InStr(rapport, "ERREUR") > 0, vbExclamation, vbInformation), "Flux Hebdo : actualisation"
    Exit Sub
Erreur:
    If calc <> 0 Then Application.Calculation = calc
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False
    MsgBox "L'actualisation s'est arrêtée :" & vbLf & Err.Description, vbExclamation, "Flux Hebdo"
End Sub

' Crée les requêtes absentes et met à jour celles dont le code a changé
Private Sub InstallerRequetes()
    Dim ws As Worksheet, r As Long, nom As String, code As String, q As WorkbookQuery
    Set ws = ThisWorkbook.Worksheets(FEUILLE_M)
    r = 2
    Do While Trim(CStr(ws.Cells(r, 1).Value)) <> ""
        nom = Trim(CStr(ws.Cells(r, 1).Value))
        code = CStr(ws.Cells(r, 2).Value)
        Set q = Nothing
        On Error Resume Next
        Set q = ThisWorkbook.Queries(nom)
        On Error GoTo 0
        If q Is Nothing Then
            ThisWorkbook.Queries.Add Name:=nom, Formula:=code
        ElseIf q.Formula <> code Then
            q.Formula = code
        End If
        r = r + 1
    Loop
End Sub

' Actualise, dans l'ordre de la feuille _M, chaque requête chargée dans un tableau
Private Function ActualiserTableaux() As String
    Dim ws As Worksheet, r As Long, nom As String, lo As ListObject, s As String, t0 As Double
    Set ws = ThisWorkbook.Worksheets(FEUILLE_M)
    r = 2
    Do While Trim(CStr(ws.Cells(r, 1).Value)) <> ""
        If Trim(CStr(ws.Cells(r, 3).Value)) <> "" Then
            nom = Trim(CStr(ws.Cells(r, 1).Value))
            Application.StatusBar = "Flux Hebdo : actualisation de " & nom & "..."
            Err.Clear
            t0 = Timer
            On Error Resume Next
            Set lo = Nothing
            Set lo = TableauRequete(nom, CStr(ws.Cells(r, 3).Value), CStr(ws.Cells(r, 4).Value))
            If Err.Number = 0 Then lo.QueryTable.Refresh BackgroundQuery:=False
            If Err.Number <> 0 Then
                s = s & "ERREUR " & nom & " : " & Left(Err.Description, 250) & vbLf
            Else
                s = s & "OK " & nom & " : " & lo.ListRows.Count & " lignes (" & Format(Timer - t0, "0") & " s)" & vbLf
            End If
            On Error GoTo 0
        End If
        r = r + 1
    Loop
    ActualiserTableaux = s
End Function

' Tableau lié à la requête : celui du classeur s'il est bien relié, sinon il est recréé au même endroit
Private Function TableauRequete(nom As String, feuille As String, cellule As String) As ListObject
    Dim ws As Worksheet, lo As ListObject, relie As Boolean
    Set ws = ThisWorkbook.Worksheets(feuille)
    For Each lo In ws.ListObjects
        If lo.Name = nom Then
            relie = False
            On Error Resume Next
            relie = (InStr(1, lo.QueryTable.Connection, "Location=" & nom & ";", vbTextCompare) > 0)
            On Error GoTo 0
            If relie Then
                lo.QueryTable.BackgroundQuery = False
                Set TableauRequete = lo
                Exit Function
            End If
            lo.Delete
            Exit For
        End If
    Next lo
    Set lo = ws.ListObjects.Add(SourceType:=0, Source:= _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & nom & ";Extended Properties=""""", _
        Destination:=ws.Range(cellule))
    With lo.QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [" & nom & "]")
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .BackgroundQuery = False
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = False
        .PreserveColumnInfo = True
    End With
    lo.DisplayName = nom
    Set TableauRequete = lo
End Function

Private Function ZoneCollage() As Range
    Set ZoneCollage = ThisWorkbook.Names(PLAGE_COLLAGE).RefersToRange
End Function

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
    RemettreEntetes
    MsgBox "Le collage a échoué : " & Err.Description & vbLf & _
        "Copiez les lignes dans Access (Ctrl+C) puis recommencez.", vbExclamation, "Flux Hebdo"
End Sub

Public Sub EffacerCollageAffretement()
    ZoneCollage.ClearContents
    RemettreEntetes
    ThisWorkbook.Worksheets(FEUILLE_COLLAGE).Activate
    ZoneCollage.Cells(1, 1).Select
End Sub

Private Sub RemettreEntetes()
    ZoneCollage.Rows(1).Resize(1, 22).Value = Array("affret", "Prep", "Code Depot", "Liv", "Date enlevement", _
        "code transporteur", "Nom transporteur", "CodeClient", "nom", "ville", "rue", "rue 4", "cp", "NbPalettes_Ent", _
        "NbCouches_Ent", "NbColis_Detail", "NbCartons_PK", "poids taxable", "Pds brut", "blocs", "Palettes", "commentaires")
End Sub

Private Function EtatSources() As String
    Dim lo As ListObject, r As ListRow, s As String
    On Error Resume Next
    Set lo = ThisWorkbook.Worksheets("Paramètres").ListObjects("Sources")
    If lo Is Nothing Then Exit Function
    For Each r In lo.ListRows
        s = s & r.Range.Cells(1, 1).Value & " : "
        If CStr(r.Range.Cells(1, 3).Value) <> "" Then s = s & r.Range.Cells(1, 3).Value & " - "
        s = s & r.Range.Cells(1, 6).Value & vbLf
    Next r
    EtatSources = s
End Function

' ---------------------------------------------------------------- filtres circuit (boutons du tableau de bord)
' Une case cochée = "Oui" en AY14 (Entrepot), AY15 (MDD), AY16 (Export) ou AY17 (Interco). Sans case cochée, la liste Circuit (J1) s'applique.
Public Sub FiltreEntrepot()
    BasculerFiltre "Entrepot", 14
End Sub

Public Sub FiltreMDD()
    BasculerFiltre "MDD", 15
End Sub

Public Sub FiltreExport()
    BasculerFiltre "Export", 16
End Sub

Public Sub FiltreInterco()
    BasculerFiltre "Interco", 17
End Sub

Private Sub BasculerFiltre(ByVal circuit As String, ByVal ligne As Long)
    Dim ws As Worksheet, coche As Boolean
    Set ws = ThisWorkbook.Worksheets("Tableau de bord")
    coche = (ws.Cells(ligne, 51).Value <> "Oui")
    ws.Cells(ligne, 51).Value = IIf(coche, "Oui", "")
    AfficherFiltre ws, circuit, coche
    If Application.Calculation = xlCalculationManual Then Application.Calculate
End Sub

Private Sub AfficherFiltre(ByVal ws As Worksheet, ByVal circuit As String, ByVal coche As Boolean)
    On Error Resume Next
    With ws.Shapes("Filtre " & circuit)
        .Fill.ForeColor.RGB = IIf(coche, RGB(47, 93, 138), RGB(220, 230, 241))
        .TextFrame2.TextRange.Text = IIf(coche, ChrW(9745), ChrW(9744)) & " " & circuit
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(coche, RGB(255, 255, 255), RGB(31, 58, 95))
    End With
End Sub

' ---------------------------------------------------------------- Planning détaillé : remise à zéro des filtres
Public Sub EffacerFiltresDetail()
    With ThisWorkbook.Worksheets("Planning détaillé")
        .Range("C3").Formula = "='Planning du jour'!$C$3"
        .Range("C4").Value = "Tous"
        .Range("U3").Value = ""
        .Range("U4").Value = ""
        .Range("AI3").Value = "Toutes"
        .Range("AI4").Value = "Toutes"
    End With
    If Application.Calculation = xlCalculationManual Then Application.Calculate
End Sub
