Attribute VB_Name = "mod_GanttVisualRegression"
Option Explicit

' Nom et mission : mod_GanttVisualRegression fournit un outil explicite de comparaison de l'état visuel Excel du Gantt.
' Responsabilité : relève les propriétés des formes, cellules, dimensions et fusions puis compare leurs signatures enregistrées.
' Entrées : feuille GANTT ou feuille désignée, fichiers de signatures avant/après et chemins de rapport.
' Sorties : dictionnaires de propriétés, fichiers TSV, rapports d'écarts et résultats de contrôles du harnais.
' Interactions : consulte les états du Gantt, de la simulation, du déplacement et des dépendances SVG ; écrit ses preuves dans performance_audit.
' Limites : ne participe pas au rendu produit ; une signature peut être partielle après erreur et ne remplace pas une inspection du rendu à l'écran. Le test de mutation déplace temporairement une forme et se réserve aux copies de test.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Harnais de preuve du contrat Gantt Visual Regression sur des copies de test.
' N'appartient a aucun workflow produit et ne doit pas etre appele en usage normal.
'
' EN
' Proof harness for the Gantt Visual Regression contract on test copies.
' Is not production workflow code and must not run during normal use.
'
' CONTRATS / CONTRACTS : GanttVR_CaptureSignature, GanttVR_CaptureToFile, GanttVR_SaveSignature, GanttVR_CompareSignatureFiles, GanttVR_CompareToReport, GanttVR_SmokeSelfCompare, GanttVR_SmokeDetectIntentionalChange
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private Const GANTT_VR_VERSION As String = "1.0"
Private Const GANTT_VR_SHEET As String = "GANTT"
Private Const GANTT_VR_FIRST_TIMELINE_COL As Long = 11
Private Const GANTT_VR_FIRST_TASK_ROW As Long = 5
Private Const GANTT_VR_HEADER_ROW_1 As Long = 3
Private Const GANTT_VR_HEADER_ROW_2 As Long = 4
Private Const GANTT_VR_GEOMETRY_TOLERANCE As Double = 0.01
Private Const GANTT_VR_MAX_CELL_SCAN_ROWS As Long = 2000
Private Const GANTT_VR_MAX_CELL_SCAN_COLS As Long = 1000
Private Const GANTT_VR_TRACE_CAPTURE As Boolean = False

' Réunit les propriétés de la feuille et de ses objets dans une signature comparable. Retourne ce qui a déjà été capturé si une erreur interrompt le relevé.
Public Function GanttVR_CaptureSignature(Optional ByVal sheetName As String = GANTT_VR_SHEET) As Object

    Dim signature As Object
    Dim ws As Worksheet

    Set signature = CreateObject("Scripting.Dictionary")

    On Error GoTo SafeExit

    Set ws = ThisWorkbook.Worksheets(sheetName)

    GanttVR_DebugTrace "meta:start"
    GanttVR_AddMetaSignature signature, ws
    GanttVR_DebugTrace "sheet:start"
    GanttVR_AddSheetSignature signature, ws
    GanttVR_DebugTrace "shapes:start"
    GanttVR_AddShapeSignatures signature, ws
    GanttVR_DebugTrace "timeline:start"
    GanttVR_AddTimelineSignature signature, ws
    GanttVR_DebugTrace "leftpane:start"
    GanttVR_AddLeftPaneSignature signature, ws
    GanttVR_DebugTrace "merges:start"
    GanttVR_AddMergedCellsSignature signature, ws
    GanttVR_DebugTrace "capture:done"

SafeExit:
    Set GanttVR_CaptureSignature = signature

End Function

' Capture l'état courant du Gantt, l'enregistre dans le fichier choisi ou horodaté et renvoie ce chemin.
Public Function GanttVR_CaptureToFile(Optional ByVal outputPath As String = "") As String

    Dim signature As Object
    Dim finalPath As String

    If Trim$(outputPath) = "" Then
        finalPath = GanttVR_DefaultSignaturePath("gantt_signature")
    Else
        finalPath = outputPath
    End If

    Set signature = GanttVR_CaptureSignature(GANTT_VR_SHEET)
    GanttVR_SaveSignature signature, finalPath

    GanttVR_CaptureToFile = finalPath

End Function

' Écrit les propriétés triées dans un fichier TSV avec un marqueur de version et un échappement des champs.
Public Sub GanttVR_SaveSignature(ByVal signature As Object, ByVal outputPath As String)

    Dim fso As Object
    Dim stream As Object
    Dim keys As Object
    Dim key As Variant

    If signature Is Nothing Then Exit Sub
    If Trim$(outputPath) = "" Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    GanttVR_EnsureFolder fso.GetParentFolderName(outputPath)

    Set keys = GanttVR_SortedKeys(signature)
    Set stream = fso.CreateTextFile(outputPath, True, False)

    stream.WriteLine "#GANTT_VISUAL_SIGNATURE" & vbTab & GANTT_VR_VERSION
    For Each key In keys
        stream.WriteLine GanttVR_EncodeField(CStr(key)) & vbTab & GanttVR_EncodeField(CStr(signature(CStr(key))))
    Next key

    stream.Close

End Sub

' Charge deux relevés, compte leurs propriétés différentes et écrit éventuellement le rapport détaillé.
Public Function GanttVR_CompareSignatureFiles( _
    ByVal beforePath As String, _
    ByVal afterPath As String, _
    Optional ByVal reportPath As String = "") As Long

    Dim beforeSig As Object
    Dim afterSig As Object
    Dim reportText As String
    Dim diffCount As Long

    Set beforeSig = GanttVR_LoadSignature(beforePath)
    Set afterSig = GanttVR_LoadSignature(afterPath)

    reportText = GanttVR_BuildComparisonReport(beforeSig, afterSig, beforePath, afterPath, diffCount)

    If Trim$(reportPath) <> "" Then
        GanttVR_WriteTextFile reportPath, reportText
    End If

    GanttVR_CompareSignatureFiles = diffCount

End Function

' Lance la comparaison de deux fichiers et renvoie le chemin du rapport créé.
Public Function GanttVR_CompareToReport( _
    ByVal beforePath As String, _
    ByVal afterPath As String, _
    Optional ByVal reportPath As String = "") As String

    Dim finalReportPath As String
    Dim diffCount As Long

    If Trim$(reportPath) = "" Then
        finalReportPath = GanttVR_DefaultSignaturePath("gantt_visual_compare", ".md")
    Else
        finalReportPath = reportPath
    End If

    diffCount = GanttVR_CompareSignatureFiles(beforePath, afterPath, finalReportPath)
    GanttVR_CompareToReport = finalReportPath

End Function

' Teste la stabilité du harnais en comparant deux captures successives du même Gantt ; ne vérifie pas sa conformité métier.
Public Function GanttVR_SmokeSelfCompare(Optional ByVal reportPath As String = "") As Boolean

    Dim beforePath As String
    Dim afterPath As String
    Dim finalReportPath As String
    Dim diffCount As Long

    beforePath = GanttVR_DefaultSignaturePath("gantt_self_before")
    afterPath = GanttVR_DefaultSignaturePath("gantt_self_after")

    GanttVR_CaptureToFile beforePath
    GanttVR_CaptureToFile afterPath

    If Trim$(reportPath) = "" Then
        finalReportPath = GanttVR_DefaultSignaturePath("gantt_self_compare", ".md")
    Else
        finalReportPath = reportPath
    End If

    diffCount = GanttVR_CompareSignatureFiles(beforePath, afterPath, finalReportPath)
    GanttVR_SmokeSelfCompare = (diffCount = 0)

End Function

' Sur une copie de test, décale une forme importante d'un point, vérifie que la comparaison détecte ce changement puis tente de restaurer sa position.
Public Function GanttVR_SmokeDetectIntentionalChange(Optional ByVal reportPath As String = "") As Boolean

    Dim ws As Worksheet
    Dim beforePath As String
    Dim afterPath As String
    Dim finalReportPath As String
    Dim shp As Shape
    Dim targetShape As Shape
    Dim oldLeft As Double
    Dim diffCount As Long

    On Error GoTo SafeExit

    Set ws = ThisWorkbook.Worksheets(GANTT_VR_SHEET)

    For Each shp In ws.Shapes
        If GanttVR_IsImportantShapeName(shp.Name) Then
            Set targetShape = shp
            Exit For
        End If
    Next shp

    If targetShape Is Nothing Then Exit Function

    beforePath = GanttVR_DefaultSignaturePath("gantt_mutation_before")
    afterPath = GanttVR_DefaultSignaturePath("gantt_mutation_after")

    GanttVR_CaptureToFile beforePath

    oldLeft = targetShape.Left
    targetShape.Left = oldLeft + 1#
    GanttVR_CaptureToFile afterPath
    targetShape.Left = oldLeft

    If Trim$(reportPath) = "" Then
        finalReportPath = GanttVR_DefaultSignaturePath("gantt_mutation_compare", ".md")
    Else
        finalReportPath = reportPath
    End If

    diffCount = GanttVR_CompareSignatureFiles(beforePath, afterPath, finalReportPath)
    GanttVR_SmokeDetectIntentionalChange = (diffCount > 0)
    Exit Function

SafeExit:
    On Error Resume Next
    If Not targetShape Is Nothing Then targetShape.Left = oldLeft
    GanttVR_SmokeDetectIntentionalChange = False

End Function

' Ajoute l'identité du classeur, les dimensions générales et les états de vue, de simulation et de surveillance accessibles au moment du relevé.
Private Sub GanttVR_AddMetaSignature(ByVal signature As Object, ByVal ws As Worksheet)

    GanttVR_Add signature, "META|HarnessVersion", GANTT_VR_VERSION
    GanttVR_Add signature, "META|WorkbookName", ThisWorkbook.Name
    GanttVR_Add signature, "META|SheetName", ws.Name
    GanttVR_Add signature, "META|ShapeCount", CStr(ws.Shapes.Count)
    GanttVR_Add signature, "META|UsedRangeAddress", ws.UsedRange.Address(False, False)

    On Error Resume Next
    GanttVR_Add signature, "STATE|GanttViewMode", GetGanttViewMode()
    GanttVR_Add signature, "STATE|TimelineScaleMode", GetGanttTimelineScaleMode()
    GanttVR_Add signature, "STATE|ShowCriticalPath", CStr(GetGanttShowCriticalPath())
    GanttVR_Add signature, "STATE|PendingRenderMode", GanttLive_GetPendingRenderMode()
    GanttVR_Add signature, "STATE|ActiveSimulationMode", GanttLive_GetActiveSimulationMode()
    GanttVR_Add signature, "STATE|IsScenarioActive", CStr(GanttLive_IsScenarioActive())
    GanttVR_Add signature, "STATE|IsLiveTestActive", CStr(GanttLive_IsLiveTestActive())
    GanttVR_Add signature, "STATE|HasPendingGeometryRepair", CStr(Gantt_HasPendingGeometryRepair())
    GanttVR_Add signature, "STATE|PendingGeometryRepairCount", CStr(Gantt_PendingGeometryRepairCount())
    GanttVR_Add signature, "STATE|DragIsWatching", CStr(GanttDrag_IsWatching())
    On Error GoTo 0

End Sub

' Relève la largeur et le masquage des colonnes, la hauteur et le masquage des lignes ainsi que le gel des volets de la fenêtre active.
Private Sub GanttVR_AddSheetSignature(ByVal signature As Object, ByVal ws As Worksheet)

    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long

    lastRow = GanttVR_LastGanttRow(ws)
    lastCol = GanttVR_LastTimelineCol(ws)

    If lastRow < 1 Then lastRow = 1
    If lastCol < 1 Then lastCol = 1
    If lastRow > GANTT_VR_MAX_CELL_SCAN_ROWS Then lastRow = GANTT_VR_MAX_CELL_SCAN_ROWS
    If lastCol > GANTT_VR_MAX_CELL_SCAN_COLS Then lastCol = GANTT_VR_MAX_CELL_SCAN_COLS

    GanttVR_Add signature, "SHEET|LastRow", CStr(lastRow)
    GanttVR_Add signature, "SHEET|LastCol", CStr(lastCol)
    On Error Resume Next
    GanttVR_Add signature, "SHEET|FreezePanes", CStr(ActiveWindow.FreezePanes)
    On Error GoTo 0

    For c = 1 To lastCol
        GanttVR_Add signature, "COL|" & GanttVR_PadLong(c) & "|Width", GanttVR_FormatDouble(ws.Columns(c).ColumnWidth)
        GanttVR_Add signature, "COL|" & GanttVR_PadLong(c) & "|Hidden", CStr(ws.Columns(c).Hidden)
    Next c

    For r = 1 To lastRow
        GanttVR_Add signature, "ROW|" & GanttVR_PadLong(r) & "|Height", GanttVR_FormatDouble(ws.Rows(r).RowHeight)
        GanttVR_Add signature, "ROW|" & GanttVR_PadLong(r) & "|Hidden", CStr(ws.Rows(r).Hidden)
    Next r

End Sub

' Parcourt les formes de la feuille pour ajouter leurs propriétés à la signature.
Private Sub GanttVR_AddShapeSignatures(ByVal signature As Object, ByVal ws As Worksheet)

    Dim shp As Shape

    For Each shp In ws.Shapes
        GanttVR_DebugTrace "shape:" & shp.Name
        GanttVR_AddShapeSignature signature, shp
    Next shp

End Sub

' Ajoute une étape horodatée au journal de capture uniquement lorsque la trace détaillée du harnais est activée.
Private Sub GanttVR_DebugTrace(ByVal messageText As String)

    Dim fso As Object
    Dim stream As Object
    Dim folderPath As String
    Dim filePath As String

    If Not GANTT_VR_TRACE_CAPTURE Then Exit Sub

    On Error Resume Next
    folderPath = ThisWorkbook.Path & Application.PathSeparator & "performance_audit" & Application.PathSeparator & "gantt_visual_regression"
    GanttVR_EnsureFolder folderPath
    filePath = folderPath & Application.PathSeparator & "_last_capture_trace.txt"
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.OpenTextFile(filePath, 8, True, False)
    stream.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & messageText
    stream.Close
    On Error GoTo 0

End Sub

' Décrit une forme par sa géométrie, sa visibilité, son ordre et ses attributs, puis relève son style, son texte pertinent et ses éventuels enfants groupés.
Private Sub GanttVR_AddShapeSignature(ByVal signature As Object, ByVal shp As Shape)

    Dim prefix As String

    prefix = "SHAPE|" & GanttVR_NormalizeKeyPart(shp.Name) & "|"

    GanttVR_Add signature, prefix & "Name", shp.Name
    GanttVR_Add signature, prefix & "Family", GanttVR_ShapeFamily(shp.Name)
    GanttVR_Add signature, prefix & "Type", GanttVR_SafeLongProperty(shp, "Type")
    GanttVR_Add signature, prefix & "AutoShapeType", GanttVR_SafeLongProperty(shp, "AutoShapeType")
    GanttVR_Add signature, prefix & "Left", GanttVR_FormatDouble(shp.Left)
    GanttVR_Add signature, prefix & "Top", GanttVR_FormatDouble(shp.Top)
    GanttVR_Add signature, prefix & "Width", GanttVR_FormatDouble(shp.Width)
    GanttVR_Add signature, prefix & "Height", GanttVR_FormatDouble(shp.Height)
    GanttVR_Add signature, prefix & "Rotation", GanttVR_FormatDouble(shp.Rotation)
    GanttVR_Add signature, prefix & "Visible", CStr(shp.Visible)
    GanttVR_Add signature, prefix & "ZOrderPosition", GanttVR_SafeLongProperty(shp, "ZOrderPosition")
    GanttVR_Add signature, prefix & "OnAction", GanttVR_SafeStringProperty(shp, "OnAction")
    GanttVR_Add signature, prefix & "Placement", GanttVR_SafeLongProperty(shp, "Placement")
    GanttVR_Add signature, prefix & "Locked", GanttVR_SafeBoolProperty(shp, "Locked")
    GanttVR_Add signature, prefix & "AlternativeText", GanttVR_SafeStringProperty(shp, "AlternativeText")
    GanttVR_Add signature, prefix & "NameHash", CStr(Len(shp.Name)) & ":" & shp.Name

    If shp.Type <> msoLine Then GanttVR_AddFillSignature signature, prefix, shp
    GanttVR_AddLineSignature signature, prefix, shp
    If GanttVR_ShouldCaptureShapeText(shp.Name) Then GanttVR_AddTextSignature signature, prefix, shp
    If shp.Type = msoGroup Then GanttVR_AddGroupSignature signature, prefix, shp

End Sub

' Relève les couleurs, la transparence et le type de remplissage disponibles pour une forme.
Private Sub GanttVR_AddFillSignature(ByVal signature As Object, ByVal prefix As String, ByVal shp As Shape)

    On Error Resume Next
    GanttVR_Add signature, prefix & "Fill.Visible", CStr(shp.Fill.Visible)
    GanttVR_Add signature, prefix & "Fill.ForeColor.RGB", CStr(shp.Fill.ForeColor.RGB)
    GanttVR_Add signature, prefix & "Fill.BackColor.RGB", CStr(shp.Fill.BackColor.RGB)
    GanttVR_Add signature, prefix & "Fill.Transparency", GanttVR_FormatDouble(shp.Fill.Transparency)
    GanttVR_Add signature, prefix & "Fill.Type", CStr(shp.Fill.Type)
    GanttVR_Add signature, prefix & "Fill.Pattern", CStr(shp.Fill.Pattern)
    On Error GoTo 0

End Sub

' Capture l'apparence du contour et, pour une ligne, les caractéristiques de ses flèches.
Private Sub GanttVR_AddLineSignature(ByVal signature As Object, ByVal prefix As String, ByVal shp As Shape)

    On Error Resume Next
    GanttVR_Add signature, prefix & "Line.Visible", CStr(shp.Line.Visible)
    GanttVR_Add signature, prefix & "Line.ForeColor.RGB", CStr(shp.Line.ForeColor.RGB)
    GanttVR_Add signature, prefix & "Line.BackColor.RGB", CStr(shp.Line.BackColor.RGB)
    GanttVR_Add signature, prefix & "Line.Transparency", GanttVR_FormatDouble(shp.Line.Transparency)
    GanttVR_Add signature, prefix & "Line.Weight", GanttVR_FormatDouble(shp.Line.Weight)
    GanttVR_Add signature, prefix & "Line.DashStyle", CStr(shp.Line.DashStyle)
    GanttVR_Add signature, prefix & "Line.Style", CStr(shp.Line.Style)
    If shp.Type = msoLine Then
        GanttVR_Add signature, prefix & "Line.BeginArrowheadStyle", CStr(shp.Line.BeginArrowheadStyle)
        GanttVR_Add signature, prefix & "Line.EndArrowheadStyle", CStr(shp.Line.EndArrowheadStyle)
        GanttVR_Add signature, prefix & "Line.BeginArrowheadLength", CStr(shp.Line.BeginArrowheadLength)
        GanttVR_Add signature, prefix & "Line.EndArrowheadLength", CStr(shp.Line.EndArrowheadLength)
        GanttVR_Add signature, prefix & "Line.BeginArrowheadWidth", CStr(shp.Line.BeginArrowheadWidth)
        GanttVR_Add signature, prefix & "Line.EndArrowheadWidth", CStr(shp.Line.EndArrowheadWidth)
    End If
    On Error GoTo 0

End Sub

' Lit le texte d'une forme avec recours à l'ancien objet texte Excel, puis consigne ses marges et sa typographie lorsqu'elle contient du texte.
Private Sub GanttVR_AddTextSignature(ByVal signature As Object, ByVal prefix As String, ByVal shp As Shape)

    Dim txt As String

    txt = ""
    On Error Resume Next
    If shp.TextFrame2.HasText Then txt = shp.TextFrame2.TextRange.Text
    If Err.Number <> 0 Then Err.Clear
    If txt = "" Then txt = shp.TextFrame.Characters.Text

    GanttVR_Add signature, prefix & "Text", txt
    GanttVR_Add signature, prefix & "Text.Length", CStr(Len(txt))
    If Len(txt) > 0 Then
        GanttVR_Add signature, prefix & "TextFrame2.VerticalAnchor", CStr(shp.TextFrame2.VerticalAnchor)
        GanttVR_Add signature, prefix & "TextFrame2.MarginLeft", GanttVR_FormatDouble(shp.TextFrame2.MarginLeft)
        GanttVR_Add signature, prefix & "TextFrame2.MarginRight", GanttVR_FormatDouble(shp.TextFrame2.MarginRight)
        GanttVR_Add signature, prefix & "TextFrame2.MarginTop", GanttVR_FormatDouble(shp.TextFrame2.MarginTop)
        GanttVR_Add signature, prefix & "TextFrame2.MarginBottom", GanttVR_FormatDouble(shp.TextFrame2.MarginBottom)
        GanttVR_Add signature, prefix & "Font.Name", shp.TextFrame2.TextRange.Font.Name
        GanttVR_Add signature, prefix & "Font.Size", GanttVR_FormatDouble(shp.TextFrame2.TextRange.Font.Size)
        GanttVR_Add signature, prefix & "Font.Bold", CStr(shp.TextFrame2.TextRange.Font.Bold)
        GanttVR_Add signature, prefix & "Font.Italic", CStr(shp.TextFrame2.TextRange.Font.Italic)
        GanttVR_Add signature, prefix & "Font.FillColor", CStr(shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB)
    End If
    On Error GoTo 0

End Sub

' Consigne le nombre et les noms des éléments d'un groupe, sans relever récursivement leurs propriétés.
Private Sub GanttVR_AddGroupSignature(ByVal signature As Object, ByVal prefix As String, ByVal shp As Shape)

    Dim i As Long
    Dim names As String

    On Error Resume Next
    GanttVR_Add signature, prefix & "GroupItems.Count", CStr(shp.GroupItems.Count)
    For i = 1 To shp.GroupItems.Count
        If names <> "" Then names = names & "|"
        names = names & shp.GroupItems(i).Name
    Next i
    GanttVR_Add signature, prefix & "GroupItems.Names", names
    On Error GoTo 0

End Sub

' Capture les deux lignes d'en-têtes de la frise et le nombre de colonnes temporelles détectées.
Private Sub GanttVR_AddTimelineSignature(ByVal signature As Object, ByVal ws As Worksheet)

    Dim lastCol As Long
    Dim c As Long
    Dim keyCol As String

    lastCol = GanttVR_LastTimelineCol(ws)
    If lastCol < GANTT_VR_FIRST_TIMELINE_COL Then Exit Sub

    GanttVR_Add signature, "TIMELINE|FirstCol", CStr(GANTT_VR_FIRST_TIMELINE_COL)
    GanttVR_Add signature, "TIMELINE|LastCol", CStr(lastCol)
    GanttVR_Add signature, "TIMELINE|SlotCount", CStr(lastCol - GANTT_VR_FIRST_TIMELINE_COL + 1)

    For c = GANTT_VR_FIRST_TIMELINE_COL To lastCol
        keyCol = GanttVR_PadLong(c)
        GanttVR_AddCellSignature signature, ws.Cells(GANTT_VR_HEADER_ROW_1, c), "TIMELINE|COL|" & keyCol & "|Header1"
        GanttVR_AddCellSignature signature, ws.Cells(GANTT_VR_HEADER_ROW_2, c), "TIMELINE|COL|" & keyCol & "|Header2"
    Next c

End Sub

' Relève les valeurs et formats des dix premières colonnes du Gantt jusqu'à sa dernière ligne détectée.
Private Sub GanttVR_AddLeftPaneSignature(ByVal signature As Object, ByVal ws As Worksheet)

    Dim lastRow As Long
    Dim r As Long
    Dim c As Long

    lastRow = GanttVR_LastGanttRow(ws)
    If lastRow < 1 Then Exit Sub

    For r = 1 To lastRow
        For c = 1 To 10
            GanttVR_AddCellSignature signature, ws.Cells(r, c), "CELL|" & GanttVR_PadLong(r) & "|" & GanttVR_PadLong(c)
        Next c
    Next r

End Sub

' Recherche les fusions dans les en-têtes et le volet gauche, avec des bornes de parcours et sans compter deux fois une même zone.
Private Sub GanttVR_AddMergedCellsSignature(ByVal signature As Object, ByVal ws As Worksheet)

    Dim seen As Object
    Dim lastRow As Long
    Dim lastCol As Long

    Set seen = CreateObject("Scripting.Dictionary")

    lastRow = GanttVR_LastGanttRow(ws)
    lastCol = GanttVR_LastTimelineCol(ws)
    If lastRow < GANTT_VR_HEADER_ROW_2 Then lastRow = GANTT_VR_HEADER_ROW_2
    If lastCol < 10 Then lastCol = 10
    If lastRow > GANTT_VR_MAX_CELL_SCAN_ROWS Then lastRow = GANTT_VR_MAX_CELL_SCAN_ROWS
    If lastCol > GANTT_VR_MAX_CELL_SCAN_COLS Then lastCol = GANTT_VR_MAX_CELL_SCAN_COLS

    GanttVR_AddMergedCellsInRange signature, seen, ws.Range(ws.Cells(1, 1), ws.Cells(GANTT_VR_HEADER_ROW_2, lastCol))
    GanttVR_AddMergedCellsInRange signature, seen, ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, 10))

End Sub

' Ajoute chaque zone fusionnée rencontrée dans une plage si elle n'a pas déjà été relevée.
Private Sub GanttVR_AddMergedCellsInRange(ByVal signature As Object, ByVal seen As Object, ByVal scanRange As Range)

    Dim cell As Range
    Dim areaAddress As String

    For Each cell In scanRange.Cells
        If cell.MergeCells Then
            areaAddress = cell.MergeArea.Address(False, False)
            If Not seen.Exists(areaAddress) Then
                seen(areaAddress) = True
                GanttVR_Add signature, "MERGE|" & areaAddress, areaAddress
            End If
        End If
    Next cell

End Sub

' Enregistre la valeur, le format, les couleurs, les alignements, la fusion et le verrouillage d'une cellule pour la comparaison.
Private Sub GanttVR_AddCellSignature(ByVal signature As Object, ByVal cell As Range, ByVal keyPrefix As String)

    On Error Resume Next
    GanttVR_Add signature, keyPrefix & "|Address", cell.Address(False, False)
    GanttVR_Add signature, keyPrefix & "|Value", GanttVR_CellText(cell)
    GanttVR_Add signature, keyPrefix & "|NumberFormat", CStr(cell.NumberFormat)
    GanttVR_Add signature, keyPrefix & "|Interior.Color", CStr(cell.Interior.Color)
    GanttVR_Add signature, keyPrefix & "|Font.Name", CStr(cell.Font.Name)
    GanttVR_Add signature, keyPrefix & "|Font.Size", GanttVR_FormatDouble(cell.Font.Size)
    GanttVR_Add signature, keyPrefix & "|Font.Bold", CStr(cell.Font.Bold)
    GanttVR_Add signature, keyPrefix & "|Font.Italic", CStr(cell.Font.Italic)
    GanttVR_Add signature, keyPrefix & "|Font.Color", CStr(cell.Font.Color)
    GanttVR_Add signature, keyPrefix & "|HorizontalAlignment", CStr(cell.HorizontalAlignment)
    GanttVR_Add signature, keyPrefix & "|VerticalAlignment", CStr(cell.VerticalAlignment)
    If cell.MergeCells Then
        GanttVR_Add signature, keyPrefix & "|MergeArea", cell.MergeArea.Address(False, False)
    Else
        GanttVR_Add signature, keyPrefix & "|MergeArea", ""
    End If
    GanttVR_Add signature, keyPrefix & "|Locked", CStr(cell.Locked)
    On Error GoTo 0

End Sub

' Reconstruit une signature à partir des lignes TSV ; un fichier absent donne un dictionnaire vide.
Private Function GanttVR_LoadSignature(ByVal inputPath As String) As Object

    Dim fso As Object
    Dim stream As Object
    Dim d As Object
    Dim lineText As String
    Dim parts As Variant

    Set d = CreateObject("Scripting.Dictionary")
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(inputPath) Then
        Set GanttVR_LoadSignature = d
        Exit Function
    End If

    Set stream = fso.OpenTextFile(inputPath, 1, False)
    Do While Not stream.AtEndOfStream
        lineText = stream.ReadLine
        If Left$(lineText, 1) <> "#" Then
            parts = Split(lineText, vbTab)
            If UBound(parts) >= 1 Then
                d(GanttVR_DecodeField(CStr(parts(0)))) = GanttVR_DecodeField(CStr(parts(1)))
            End If
        End If
    Loop
    stream.Close

    Set GanttVR_LoadSignature = d

End Function

' Écarte le texte des dépendances, contraintes et ligne du jour, dont l'observation repose sur les propriétés graphiques.
Private Function GanttVR_ShouldCaptureShapeText(ByVal shapeName As String) As Boolean

    Select Case GanttVR_ShapeFamily(shapeName)
        Case "DEPENDENCY", "DEPENDENCY_SVG", "CONSTRAINT", "TODAY_LINE"
            GanttVR_ShouldCaptureShapeText = False
        Case Else
            GanttVR_ShouldCaptureShapeText = True
    End Select

End Function

' Classe les propriétés en identiques, ajoutées, supprimées ou modifiées et compose le rapport, en limitant les détails par catégorie.
Private Function GanttVR_BuildComparisonReport( _
    ByVal beforeSig As Object, _
    ByVal afterSig As Object, _
    ByVal beforePath As String, _
    ByVal afterPath As String, _
    ByRef diffCount As Long) As String

    Dim report As String
    Dim allKeys As Object
    Dim key As Variant
    Dim beforeValue As String
    Dim afterValue As String
    Dim addedCount As Long
    Dim removedCount As Long
    Dim changedCount As Long
    Dim identicalCount As Long
    Dim details As String
    Dim maxDetails As Long

    Set allKeys = GanttVR_UnionSortedKeys(beforeSig, afterSig)
    maxDetails = 500

    For Each key In allKeys
        If GanttVR_ShouldIgnoreComparisonKey(CStr(key)) Then GoTo NextComparisonKey

        If beforeSig.Exists(CStr(key)) And afterSig.Exists(CStr(key)) Then
            beforeValue = CStr(beforeSig(CStr(key)))
            afterValue = CStr(afterSig(CStr(key)))
            If GanttVR_ValuesEquivalent(CStr(key), beforeValue, afterValue) Then
                identicalCount = identicalCount + 1
            Else
                changedCount = changedCount + 1
                diffCount = diffCount + 1
                If changedCount <= maxDetails Then
                    details = details & GanttVR_DiffBlock("DIFFERENCE", CStr(key), beforeValue, afterValue)
                End If
            End If
        ElseIf beforeSig.Exists(CStr(key)) Then
            removedCount = removedCount + 1
            diffCount = diffCount + 1
            If removedCount <= maxDetails Then
                details = details & GanttVR_DiffBlock("SUPPRIME / REMOVED", CStr(key), CStr(beforeSig(CStr(key))), "")
            End If
        Else
            addedCount = addedCount + 1
            diffCount = diffCount + 1
            If addedCount <= maxDetails Then
                details = details & GanttVR_DiffBlock("AJOUTE / ADDED", CStr(key), "", CStr(afterSig(CStr(key))))
            End If
        End If

NextComparisonKey:
    Next key

    report = "# Gantt Visual Regression Comparison" & vbCrLf & vbCrLf
    report = report & "- Harness version: `" & GANTT_VR_VERSION & "`" & vbCrLf
    report = report & "- Before: `" & beforePath & "`" & vbCrLf
    report = report & "- After: `" & afterPath & "`" & vbCrLf & vbCrLf
    report = report & "## Summary" & vbCrLf & vbCrLf
    report = report & "| Metric | Count |" & vbCrLf
    report = report & "|---|---:|" & vbCrLf
    report = report & "| Identical properties | " & CStr(identicalCount) & " |" & vbCrLf
    report = report & "| Added properties | " & CStr(addedCount) & " |" & vbCrLf
    report = report & "| Removed properties | " & CStr(removedCount) & " |" & vbCrLf
    report = report & "| Changed properties | " & CStr(changedCount) & " |" & vbCrLf
    report = report & "| Total differences | " & CStr(diffCount) & " |" & vbCrLf & vbCrLf

    If diffCount = 0 Then
        report = report & "## Result" & vbCrLf & vbCrLf & "No visual signature differences detected." & vbCrLf
    Else
        report = report & "## Differences" & vbCrLf & vbCrLf & details
        If diffCount > maxDetails Then
            report = report & vbCrLf & "_Report truncated to " & CStr(maxDetails) & " detail blocks._" & vbCrLf
        End If
    End If

    GanttVR_BuildComparisonReport = report

End Function

' Exclut le nom du classeur pour permettre de comparer des copies portant des noms différents.
Private Function GanttVR_ShouldIgnoreComparisonKey(ByVal keyText As String) As Boolean

    Select Case keyText
        Case "META|WorkbookName"
            GanttVR_ShouldIgnoreComparisonKey = True
    End Select

End Function

' Présente un écart avec l'objet concerné, la propriété et les valeurs avant/après dans un bloc Markdown.
Private Function GanttVR_DiffBlock(ByVal statusText As String, ByVal keyText As String, ByVal beforeValue As String, ByVal afterValue As String) As String

    Dim block As String
    Dim entityName As String
    Dim propName As String

    entityName = GanttVR_EntityFromKey(keyText)
    propName = GanttVR_PropertyFromKey(keyText)

    block = "### " & entityName & vbCrLf & vbCrLf
    block = block & "- Property: `" & propName & "`" & vbCrLf
    block = block & "- Status: **" & statusText & "**" & vbCrLf
    block = block & "- Before: `" & GanttVR_MarkdownInline(beforeValue) & "`" & vbCrLf
    block = block & "- After: `" & GanttVR_MarkdownInline(afterValue) & "`" & vbCrLf & vbCrLf

    GanttVR_DiffBlock = block

End Function

' Tire d'une clé de signature le nom d'objet ou de zone à afficher dans le rapport.
Private Function GanttVR_EntityFromKey(ByVal keyText As String) As String

    Dim parts As Variant

    parts = Split(keyText, "|")
    If UBound(parts) >= 1 Then
        If CStr(parts(0)) = "SHAPE" Then
            GanttVR_EntityFromKey = CStr(parts(1))
        ElseIf UBound(parts) >= 2 Then
            GanttVR_EntityFromKey = CStr(parts(0)) & " " & CStr(parts(1)) & " " & CStr(parts(2))
        Else
            GanttVR_EntityFromKey = CStr(parts(0)) & " " & CStr(parts(1))
        End If
    Else
        GanttVR_EntityFromKey = keyText
    End If

End Function

' Isole le dernier segment d'une clé pour identifier la propriété comparée.
Private Function GanttVR_PropertyFromKey(ByVal keyText As String) As String

    Dim pos As Long

    pos = InStrRev(keyText, "|")
    If pos > 0 Then
        GanttVR_PropertyFromKey = Mid$(keyText, pos + 1)
    Else
        GanttVR_PropertyFromKey = keyText
    End If

End Function

' Compare exactement les textes et applique une tolérance numérique aux propriétés graphiques désignées.
Private Function GanttVR_ValuesEquivalent(ByVal keyText As String, ByVal beforeValue As String, ByVal afterValue As String) As Boolean

    If beforeValue = afterValue Then
        GanttVR_ValuesEquivalent = True
        Exit Function
    End If

    If GanttVR_IsGeometryKey(keyText) Then
        If IsNumeric(beforeValue) And IsNumeric(afterValue) Then
            GanttVR_ValuesEquivalent = (Abs(CDbl(beforeValue) - CDbl(afterValue)) <= GANTT_VR_GEOMETRY_TOLERANCE)
            Exit Function
        End If
    End If

    GanttVR_ValuesEquivalent = False

End Function

' Reconnaît les propriétés de position, dimension, trait, transparence et taille de police qui acceptent la tolérance du harnais.
Private Function GanttVR_IsGeometryKey(ByVal keyText As String) As Boolean

    Dim propName As String

    propName = GanttVR_PropertyFromKey(keyText)

    Select Case propName
        Case "Left", "Top", "Width", "Height", "Rotation", "Line.Weight", "Fill.Transparency", "Line.Transparency", "Font.Size"
            GanttVR_IsGeometryKey = True
    End Select

End Function

' Inscrit la valeur d'une propriété dans la signature, en remplaçant sa valeur précédente si la clé existe.
Private Sub GanttVR_Add(ByVal signature As Object, ByVal keyText As String, ByVal valueText As String)

    signature(keyText) = valueText

End Sub

' Convertit la valeur brute d'une cellule en texte de comparaison et distingue une cellule vide d'une erreur Excel.
Private Function GanttVR_CellText(ByVal cell As Range) As String

    On Error Resume Next
    If IsError(cell.Value2) Then
        GanttVR_CellText = "#ERROR"
    ElseIf IsEmpty(cell.Value2) Then
        GanttVR_CellText = ""
    Else
        GanttVR_CellText = CStr(cell.Value2)
    End If
    On Error GoTo 0

End Function

' Classe les noms de formes en tâches, jalons, synthèses, dépendances, contraintes ou commandes pour guider le relevé.
Private Function GanttVR_ShapeFamily(ByVal shapeName As String) As String

    If shapeName = "TODAY_LINE" Then
        GanttVR_ShapeFamily = "TODAY_LINE"
    ElseIf Left$(shapeName, 5) = "TASK_" Then
        GanttVR_ShapeFamily = "TASK"
    ElseIf Left$(shapeName, 3) = "MS_" Then
        GanttVR_ShapeFamily = "MILESTONE"
    ElseIf Left$(shapeName, 4) = "SUM_" Then
        GanttVR_ShapeFamily = "SUMMARY"
    ElseIf Left$(shapeName, 4) = "DEP_" Then
        GanttVR_ShapeFamily = "DEPENDENCY"
    ElseIf GanttDependencySvg_IsLayerName(shapeName) Then
        GanttVR_ShapeFamily = "DEPENDENCY_SVG"
    ElseIf Left$(shapeName, 5) = "CSTR_" Then
        GanttVR_ShapeFamily = "CONSTRAINT"
    ElseIf InStr(1, shapeName, "Gantt", vbTextCompare) > 0 Or InStr(1, shapeName, "GANTT", vbTextCompare) > 0 Then
        GanttVR_ShapeFamily = "GANTT_UI"
    Else
        GanttVR_ShapeFamily = "OTHER"
    End If

End Function

' Sélectionne les familles graphiques du planning admises pour le test de déplacement volontaire.
Private Function GanttVR_IsImportantShapeName(ByVal shapeName As String) As Boolean

    Select Case True
        Case shapeName = "TODAY_LINE"
            GanttVR_IsImportantShapeName = True
        Case Left$(shapeName, 5) = "TASK_"
            GanttVR_IsImportantShapeName = True
        Case Left$(shapeName, 3) = "MS_"
            GanttVR_IsImportantShapeName = True
        Case Left$(shapeName, 4) = "SUM_"
            GanttVR_IsImportantShapeName = True
        Case Left$(shapeName, 4) = "DEP_"
            GanttVR_IsImportantShapeName = True
        Case GanttDependencySvg_IsLayerName(shapeName)
            GanttVR_IsImportantShapeName = True
        Case Left$(shapeName, 5) = "CSTR_"
            GanttVR_IsImportantShapeName = True
    End Select

End Function

' Retient la plus à droite des dernières cellules renseignées dans les deux lignes de la frise.
Private Function GanttVR_LastTimelineCol(ByVal ws As Worksheet) As Long

    Dim c1 As Long
    Dim c2 As Long

    c1 = ws.Cells(GANTT_VR_HEADER_ROW_1, ws.Columns.Count).End(xlToLeft).Column
    c2 = ws.Cells(GANTT_VR_HEADER_ROW_2, ws.Columns.Count).End(xlToLeft).Column

    If c1 > c2 Then
        GanttVR_LastTimelineCol = c1
    Else
        GanttVR_LastTimelineCol = c2
    End If

End Function

' Détermine la limite des lignes Gantt depuis la première colonne, avec recours à la zone utilisée si aucune tâche n'y est détectée.
Private Function GanttVR_LastGanttRow(ByVal ws As Worksheet) As Long

    Dim lastRow As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < GANTT_VR_FIRST_TASK_ROW Then lastRow = ws.UsedRange.Rows.Count
    If lastRow < 1 Then lastRow = 1

    GanttVR_LastGanttRow = lastRow

End Function

' Recherche la dernière ligne contenant une valeur ou formule et retourne au moins la ligne 1.
Private Function GanttVR_LastUsedRow(ByVal ws As Worksheet) As Long

    On Error Resume Next
    GanttVR_LastUsedRow = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    If GanttVR_LastUsedRow < 1 Then GanttVR_LastUsedRow = 1
    On Error GoTo 0

End Function

' Recherche la dernière colonne contenant une valeur ou formule et retourne au moins la colonne 1.
Private Function GanttVR_LastUsedCol(ByVal ws As Worksheet) As Long

    On Error Resume Next
    GanttVR_LastUsedCol = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    If GanttVR_LastUsedCol < 1 Then GanttVR_LastUsedCol = 1
    On Error GoTo 0

End Function

' Construit un chemin horodaté dans le dossier de preuves de régression visuelle du classeur.
Private Function GanttVR_DefaultSignaturePath(ByVal prefixText As String, Optional ByVal extensionText As String = ".tsv") As String

    Dim folderPath As String

    folderPath = ThisWorkbook.Path & Application.PathSeparator & "performance_audit" & Application.PathSeparator & "gantt_visual_regression"
    GanttVR_EnsureFolder folderPath
    GanttVR_DefaultSignaturePath = folderPath & Application.PathSeparator & prefixText & "_" & Format$(Now, "yyyymmdd_hhnnss") & extensionText

End Function

' Crée le dossier de sortie manquant et ses parents avant l'écriture des preuves.
Private Sub GanttVR_EnsureFolder(ByVal folderPath As String)

    Dim fso As Object
    Dim parentPath As String

    If Trim$(folderPath) = "" Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(folderPath) Then Exit Sub

    parentPath = fso.GetParentFolderName(folderPath)
    If Trim$(parentPath) <> "" Then
        If Not fso.FolderExists(parentPath) Then GanttVR_EnsureFolder parentPath
    End If

    fso.CreateFolder folderPath

End Sub

' Écrit le rapport fourni dans un fichier texte en créant au préalable son dossier parent.
Private Sub GanttVR_WriteTextFile(ByVal filePath As String, ByVal textValue As String)

    Dim fso As Object
    Dim stream As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    GanttVR_EnsureFolder fso.GetParentFolderName(filePath)

    Set stream = fso.CreateTextFile(filePath, True, False)
    stream.Write textValue
    stream.Close

End Sub

' Renvoie les clés d'un dictionnaire dans l'ordre textuel pour stabiliser les fichiers et rapports.
Private Function GanttVR_SortedKeys(ByVal d As Object) As Object

    Dim keys As Collection
    Dim key As Variant
    Dim values() As String
    Dim i As Long

    Set keys = New Collection
    If d Is Nothing Then
        Set GanttVR_SortedKeys = keys
        Exit Function
    End If
    If d.Count = 0 Then
        Set GanttVR_SortedKeys = keys
        Exit Function
    End If

    ReDim values(1 To d.Count)
    i = 0
    For Each key In d.Keys
        i = i + 1
        values(i) = CStr(key)
    Next key

    If UBound(values) > LBound(values) Then GanttVR_QuickSortStrings values, LBound(values), UBound(values)

    For i = LBound(values) To UBound(values)
        keys.Add values(i)
    Next i

    Set GanttVR_SortedKeys = keys

End Function

' Trie en mémoire les chaînes de clés utilisées par les signatures, sans solliciter de tri sur une feuille.
Private Sub GanttVR_QuickSortStrings(ByRef values() As String, ByVal firstIndex As Long, ByVal lastIndex As Long)

    Dim lowIndex As Long
    Dim highIndex As Long
    Dim pivotValue As String
    Dim tmpValue As String

    lowIndex = firstIndex
    highIndex = lastIndex
    pivotValue = values((firstIndex + lastIndex) \ 2)

    Do While lowIndex <= highIndex
        Do While values(lowIndex) < pivotValue
            lowIndex = lowIndex + 1
        Loop
        Do While values(highIndex) > pivotValue
            highIndex = highIndex - 1
        Loop
        If lowIndex <= highIndex Then
            tmpValue = values(lowIndex)
            values(lowIndex) = values(highIndex)
            values(highIndex) = tmpValue
            lowIndex = lowIndex + 1
            highIndex = highIndex - 1
        End If
    Loop

    If firstIndex < highIndex Then GanttVR_QuickSortStrings values, firstIndex, highIndex
    If lowIndex < lastIndex Then GanttVR_QuickSortStrings values, lowIndex, lastIndex

End Sub

' Réunit sans doublon les clés des deux signatures puis les trie pour comparer aussi les ajouts et suppressions.
Private Function GanttVR_UnionSortedKeys(ByVal a As Object, ByVal b As Object) As Object

    Dim tmp As Object
    Dim key As Variant

    Set tmp = CreateObject("Scripting.Dictionary")

    If Not a Is Nothing Then
        For Each key In a.Keys
            tmp(CStr(key)) = True
        Next key
    End If

    If Not b Is Nothing Then
        For Each key In b.Keys
            tmp(CStr(key)) = True
        Next key
    End If

    Set GanttVR_UnionSortedKeys = GanttVR_SortedKeys(tmp)

End Function

' Échappe les barres obliques inverses, tabulations et sauts de ligne afin qu'une propriété tienne dans un champ TSV.
Private Function GanttVR_EncodeField(ByVal valueText As String) As String

    valueText = Replace(valueText, "\", "\\")
    valueText = Replace(valueText, vbCrLf, "\n")
    valueText = Replace(valueText, vbCr, "\n")
    valueText = Replace(valueText, vbLf, "\n")
    valueText = Replace(valueText, vbTab, "\t")
    GanttVR_EncodeField = valueText

End Function

' Restitue les caractères échappés lors de la lecture d'un champ de signature.
Private Function GanttVR_DecodeField(ByVal valueText As String) As String

    Dim result As String
    Dim i As Long
    Dim ch As String
    Dim nextCh As String

    result = ""
    i = 1
    Do While i <= Len(valueText)
        ch = Mid$(valueText, i, 1)
        If ch = "\" And i < Len(valueText) Then
            nextCh = Mid$(valueText, i + 1, 1)
            Select Case nextCh
                Case "n"
                    result = result & vbCrLf
                    i = i + 2
                Case "t"
                    result = result & vbTab
                    i = i + 2
                Case "\"
                    result = result & "\"
                    i = i + 2
                Case Else
                    result = result & ch
                    i = i + 1
            End Select
        Else
            result = result & ch
            i = i + 1
        End If
    Loop

    GanttVR_DecodeField = result

End Function

' Neutralise les séparateurs et retours à la ligne d'un nom d'objet pour l'intégrer à une clé de signature.
Private Function GanttVR_NormalizeKeyPart(ByVal valueText As String) As String

    valueText = Replace(valueText, "|", "_")
    valueText = Replace(valueText, vbTab, "_")
    valueText = Replace(valueText, vbCr, "_")
    valueText = Replace(valueText, vbLf, "_")
    GanttVR_NormalizeKeyPart = valueText

End Function

' Écrit les mesures avec quatre décimales et un point décimal pour stabiliser leur représentation.
Private Function GanttVR_FormatDouble(ByVal value As Double) As String

    GanttVR_FormatDouble = Replace(Format$(value, "0.0000"), ",", ".")

End Function

' Présente un indice sur six chiffres pour que le tri textuel conserve l'ordre des lignes et colonnes usuelles.
Private Function GanttVR_PadLong(ByVal value As Long) As String

    GanttVR_PadLong = Right$("000000" & CStr(value), 6)

End Function

' Lit une propriété textuelle par son nom et laisse un champ vide si Excel refuse cet accès.
Private Function GanttVR_SafeStringProperty(ByVal obj As Object, ByVal propertyName As String) As String

    On Error GoTo SafeExit
    GanttVR_SafeStringProperty = CStr(CallByName(obj, propertyName, VbGet))
    Exit Function

SafeExit:
    GanttVR_SafeStringProperty = ""

End Function

' Relève une propriété entière sous forme de texte, sans arrêter la capture si elle n'est pas accessible.
Private Function GanttVR_SafeLongProperty(ByVal obj As Object, ByVal propertyName As String) As String

    On Error GoTo SafeExit
    GanttVR_SafeLongProperty = CStr(CLng(CallByName(obj, propertyName, VbGet)))
    Exit Function

SafeExit:
    GanttVR_SafeLongProperty = ""

End Function

' Convertit une propriété booléenne en champ de signature, ou laisse ce champ vide en cas d'erreur.
Private Function GanttVR_SafeBoolProperty(ByVal obj As Object, ByVal propertyName As String) As String

    On Error GoTo SafeExit
    GanttVR_SafeBoolProperty = CStr(CBool(CallByName(obj, propertyName, VbGet)))
    Exit Function

SafeExit:
    GanttVR_SafeBoolProperty = ""

End Function

' Nettoie et raccourcit une valeur pour qu'elle reste lisible dans les détails Markdown du rapport.
Private Function GanttVR_MarkdownInline(ByVal valueText As String) As String

    valueText = Replace(valueText, "`", "'")
    valueText = Replace(valueText, vbCrLf, " ")
    valueText = Replace(valueText, vbCr, " ")
    valueText = Replace(valueText, vbLf, " ")
    If Len(valueText) > 300 Then valueText = Left$(valueText, 300) & "..."
    GanttVR_MarkdownInline = valueText

End Function
