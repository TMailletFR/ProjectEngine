Attribute VB_Name = "mod_GanttSheetLayout"
Option Explicit

' Nom et mission : mod_GanttSheetLayout prépare la grille et le panneau de données de la feuille GANTT.
' Responsabilité : construire les en-têtes temporels, projeter les lignes WBS, formater les saisies de simulation et conserver certaines géométries à restaurer.
' Entrées : données WBS, correspondances de colonnes, dates de projet, échelle, lignes concernées et saisies de test sauvegardées.
' Sorties : cellules, formats, dimensions et volets figés du Gantt ; état vide et restauration différée de formes existantes.
' Interactions : utilise les réglages de langue et de dates, les règles de type de tâche, les constructeurs de calendrier et les services de simulation et de cache Gantt.
' Limites : prépare la surface Excel sans calculer le planning ni router les dépendances ; les reconstructions et mises à jour locales sont choisies par les workflows appelants.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Prepare, nettoie et finalise la surface de feuille Gantt sans dessiner les objets metier.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Prepares, clears and finalizes the Gantt sheet surface without drawing business objects.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : Gantt_SafeEmptyState, PrepareGanttDisplayOnlyLayout, PrepareGanttFullLayout, Gantt_HasPendingGeometryRepair, Gantt_PendingGeometryRepairCount, Gantt_RepairPendingGeometryIfNeeded, Gantt_CapturePendingGeometryRepair, Gantt_ClearPendingGeometryRepair
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const WBS_SHEET As String = "WBS"
Private Const WBS_TABLE As String = "tbl_WBS"
Private Const CALC_SHEET As String = "CALC"
Private Const CALC_TABLE As String = "tbl_CALC"

Private Const FIRST_TIMELINE_COL As Long = 11
Private Const TITLE_ROW As Long = 1
Private Const TOGGLE_ROW_TOP As Long = 2
Private Const TOGGLE_ROW_BOTTOM As Long = 3
Private Const HEADER_ROW_1 As Long = 3
Private Const HEADER_ROW_2 As Long = 4
Private Const FIRST_TASK_ROW As Long = 5

Private Const COL_WBS As Long = 1
Private Const COL_TASK As Long = 2
Private Const COL_START As Long = 3
Private Const COL_FINISH As Long = 4
Private Const COL_TEST_START As Long = 5
Private Const COL_TEST_FINISH As Long = 6
Private Const COL_DURATION As Long = 7
Private Const COL_PROGRESS As Long = 8
Private Const COL_TEST_PROGRESS As Long = 9
Private Const COL_LOGIC As Long = 10


Private Const GANTT_ROW_HEIGHT_HEADER_1 As Double = 21
Private Const GANTT_ROW_HEIGHT_HEADER_2 As Double = 18
Private Const GANTT_ROW_HEIGHT_TASK As Double = 18

Private Const GANTT_VIEW_DETAIL As String = "DETAIL"
Private Const GANTT_VIEW_SUMMARY As String = "SUMMARY"
Private Const GANTT_SCALE_DAY As String = "DAY"
Private Const GANTT_SCALE_WEEK As String = "WEEK"
Private Const GANTT_SCALE_MONTH As String = "MONTH"

Private gPendingGanttGeometryRepair As Boolean
Private gPendingGanttGeometrySnapshot As Object
Private gTimelineActiveLastColumn As Long

' Réapplique les dates et pourcentages de test sauvegardés aux lignes retrouvées par leur WBS, avec les formats de saisie correspondants.
Private Sub RestoreGanttTestInputs(ByVal ws As Worksheet, ByVal testInputMap As Object)

    Dim perfScope As clsPerfScope

    Dim lastRow As Long
    Dim r As Long
    Dim wbsVal As String
    Dim savedVals As Variant
    Dim dateFormat As String

    Set perfScope = Profiler_BeginScope("RestoreGanttTestInputs", "Excel Cell Write")

    If testInputMap Is Nothing Then Exit Sub

    dateFormat = Settings_GetDateNumberFormat()

    lastRow = GetLastGanttRow(ws)
    If lastRow < FIRST_TASK_ROW Then Exit Sub

    For r = FIRST_TASK_ROW To lastRow

        wbsVal = NormalizeWBS(CStr(ws.cells(r, COL_WBS).value))

        If wbsVal <> "" Then
            If testInputMap.exists(wbsVal) Then
                savedVals = testInputMap(wbsVal)

                ws.cells(r, COL_TEST_START).value = savedVals(0)
                ws.cells(r, COL_TEST_FINISH).value = savedVals(1)
                ws.cells(r, COL_TEST_PROGRESS).value = savedVals(2)

                ws.cells(r, COL_TEST_START).numberFormat = dateFormat
                ws.cells(r, COL_TEST_FINISH).numberFormat = dateFormat
                ws.cells(r, COL_TEST_PROGRESS).numberFormat = "0%"
            End If
        End If

    Next r

End Sub

' Ramène le Gantt à une surface vide avec en-têtes et commandes, en invalidant les caches de rendu et les résultats de simulation. Restaure les états Excel capturés à l'entrée.
Public Sub Gantt_SafeEmptyState()

    Dim wsGantt As Worksheet
    Dim wasGanttSheetCreated As Boolean
    Dim oldInternalWrite As Boolean
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean

    On Error GoTo SafeExit

    oldInternalWrite = GetGanttInternalWrite()
    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating

    SetGanttInternalWrite True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    EnsureGanttViewInitialized
    GanttRefresh_InvalidateDifferentialState "SafeEmptyState"
    Set wsGantt = EnsureGanttSheet(wasGanttSheetCreated)

    GanttDependencySvg_InvalidatePersistentCache wsGantt, "SafeEmptyState"
    GanttDeferredRender_Clear "SafeEmptyState"
    On Error Resume Next
    ThisWorkbook.names("_PE_GANTT_RENDERED_EXTENT").Delete
    On Error GoTo SafeExit
    ClearGanttSheet wsGantt
    SetupStaticLayout wsGantt
    If wasGanttSheetCreated Then SetupLeftPanelDefaults wsGantt
    Ensure_Gantt_Test_Buttons

    GanttDependency_ClearExpandedLinksCache
    GanttLive_SafeEmptyState

SafeExit:
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    SetGanttInternalWrite oldInternalWrite

End Sub

' Refait la partie calendrier sans réécrire le panneau gauche, rétablit les tests si leur conservation est demandée et pose le quadrillage temporel.
Public Sub PrepareGanttDisplayOnlyLayout( _
    ByVal wsGantt As Worksheet, _
    ByVal rowCount As Long, _
    ByVal projectStart As Variant, _
    ByVal totalDays As Long, _
    ByVal testInputMap As Object)

    If rowCount > 0 Then
        wsGantt.rows(FIRST_TASK_ROW & ":" & FIRST_TASK_ROW + rowCount - 1).hidden = False
    End If

    ClearGanttRightPaneOnly wsGantt
    SetupTimelineLayout wsGantt, projectStart, totalDays

    If GetGanttPreserveTestInputs() Then
        RestoreGanttTestInputs wsGantt, testInputMap
    End If

    FinalizeGanttSheet_DisplayOnly wsGantt, totalDays, rowCount

End Sub

' Reconstruit le calendrier uniquement si demandé, en nettoyant son ancienne étendue et les colonnes abandonnées pour ne pas conserver de formats hors du nouvel horizon.
Public Sub PrepareGanttDifferentialLayout( _
    ByVal wsGantt As Worksheet, _
    ByVal rowCount As Long, _
    ByVal projectStart As Variant, _
    ByVal totalDays As Long, _
    ByVal rebuildTimeline As Boolean)

    Dim lastExistingCol As Long
    Dim oldActiveLastCol As Long
    Dim newActiveLastCol As Long
    Dim usedRangeLastCol As Long
    Dim lastRenderedRow As Long

    If wsGantt Is Nothing Then Exit Sub
    If Not rebuildTimeline Then Exit Sub

    lastExistingCol = wsGantt.cells(HEADER_ROW_2, wsGantt.columns.count).End(xlToLeft).column
    If lastExistingCol < FIRST_TIMELINE_COL Then lastExistingCol = FIRST_TIMELINE_COL
    oldActiveLastCol = gTimelineActiveLastColumn
    If oldActiveLastCol < FIRST_TIMELINE_COL Then oldActiveLastCol = lastExistingCol
    If lastExistingCol > oldActiveLastCol Then oldActiveLastCol = lastExistingCol
    usedRangeLastCol = wsGantt.UsedRange.column + wsGantt.UsedRange.columns.count - 1
    If usedRangeLastCol > oldActiveLastCol Then oldActiveLastCol = usedRangeLastCol
    newActiveLastCol = FIRST_TIMELINE_COL + totalDays - 1

    On Error Resume Next
    wsGantt.Range( _
        wsGantt.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), _
        wsGantt.cells(HEADER_ROW_1, oldActiveLastCol)).UnMerge
    On Error GoTo 0

    wsGantt.Range( _
        wsGantt.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), _
        wsGantt.cells(HEADER_ROW_2, oldActiveLastCol)).ClearContents

    lastRenderedRow = FIRST_TASK_ROW + rowCount - 1
    If lastRenderedRow >= FIRST_TASK_ROW Then
        With wsGantt.Range( _
            wsGantt.cells(FIRST_TASK_ROW, FIRST_TIMELINE_COL), _
            wsGantt.cells(lastRenderedRow, oldActiveLastCol))
            .Interior.Pattern = xlNone
            .Borders.LineStyle = xlNone
        End With
    End If

    SetupTimelineLayout wsGantt, projectStart, totalDays
    FinalizeGanttSheet_DisplayOnly wsGantt, totalDays, rowCount
    If oldActiveLastCol > newActiveLastCol Then
        ClearTimelineTailCanonical wsGantt, newActiveLastCol + 1, oldActiveLastCol, lastRenderedRow
    End If

    Profiler_RecordOperation "GanttDiffTimelineRebuilds", 1, 0#
    Profiler_RecordOperation "GanttTimelineOldActiveColumns", oldActiveLastCol - FIRST_TIMELINE_COL + 1, 0#
    Profiler_RecordOperation "GanttTimelineNewActiveColumns", totalDays, 0#

End Sub


' Efface complètement la portion de calendrier devenue inutile, y compris fusions et formats, puis remet ses colonnes à la largeur standard et les rend visibles.
Public Sub ClearTimelineTailCanonical( _
    ByVal ws As Worksheet, _
    ByVal firstTailCol As Long, _
    ByVal lastTailCol As Long, _
    ByVal lastRenderedRow As Long)

    Dim perfScope As clsPerfScope
    Dim clearLastRow As Long
    Dim tailRange As Range

    Set perfScope = Profiler_BeginScope("ClearTimelineTailCanonical", "Timeline")

    If ws Is Nothing Then Exit Sub
    If firstTailCol < FIRST_TIMELINE_COL Then firstTailCol = FIRST_TIMELINE_COL
    If lastTailCol < firstTailCol Then Exit Sub

    clearLastRow = lastRenderedRow
    If ws.UsedRange.row + ws.UsedRange.rows.count - 1 > clearLastRow Then
        clearLastRow = ws.UsedRange.row + ws.UsedRange.rows.count - 1
    End If
    If clearLastRow < HEADER_ROW_1 Then clearLastRow = HEADER_ROW_2

    On Error Resume Next
    ws.Range(ws.cells(HEADER_ROW_1, firstTailCol), ws.cells(HEADER_ROW_2, lastTailCol)).UnMerge
    On Error GoTo 0

    Set tailRange = ws.Range( _
        ws.cells(HEADER_ROW_1, firstTailCol), _
        ws.cells(clearLastRow, lastTailCol))

    'Clear resets values, formulas, formatting, borders, and fill in one COM call.
    tailRange.Clear
    tailRange.EntireColumn.hidden = False
    tailRange.EntireColumn.ColumnWidth = ws.StandardWidth

    Profiler_RecordOperation "GanttTimelineTailColumnsCleared", lastTailCol - firstTailCol + 1, 0#
    Profiler_RecordOperation "GanttTimelineTailCellsCleared", tailRange.cells.CountLarge, 0#

End Sub

'------------------------------------------------------------------------------
' Updates only the left-panel rows owned by a local Gantt transaction.
'------------------------------------------------------------------------------

' Réécrit valeurs et styles du panneau gauche pour les seuls identifiants concernés dont la ligne Gantt est connue.
Public Sub GanttLayout_UpdateAffectedLeftPanelRows( _
    ByVal ws As Worksheet, _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal hasChildren As Object, _
    ByVal calcDrivingMap As Object, _
    ByVal affectedIds As Object, _
    ByVal rowById As Object)

    Dim idVal As Variant
    Dim ganttRow As Long
    Dim dataRow As Long
    Dim updatedCount As Long
    Dim dateFormat As String

    If ws Is Nothing Then Exit Sub
    If affectedIds Is Nothing Then Exit Sub
    If rowById Is Nothing Then Exit Sub

    dateFormat = Settings_GetDateNumberFormat()

    For Each idVal In affectedIds.keys
        If rowById.exists(CStr(idVal)) Then
            ganttRow = CLng(rowById(CStr(idVal)))
            dataRow = ganttRow - FIRST_TASK_ROW + 1
            If dataRow >= 1 And dataRow <= UBound(dataArr, 1) Then
                WriteLeftPanelRow ws, ganttRow, dataArr, dataRow, mapWBS, dateFormat
                ApplyRowStyle ws, ganttRow, dataArr, dataRow, mapWBS, hasChildren, calcDrivingMap
                updatedCount = updatedCount + 1
            End If
        End If
    Next idVal

    Profiler_RecordOperation "GanttLocalPanelRowsWritten", updatedCount, 0#

End Sub

' Reconstruit cellules, calendrier et panneau gauche en conservant les formes pour leur réconciliation ultérieure ; restaure les tests si demandé. Les largeurs par défaut et le gel des volets ne sont appliqués que dans les cas prévus.
Public Sub PrepareGanttFullLayout( _
    ByVal wsGantt As Worksheet, _
    ByVal dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal hasChildren As Object, _
    ByVal calcDrivingMap As Object, _
    ByVal rowCount As Long, _
    ByVal projectStart As Variant, _
    ByVal totalDays As Long, _
    ByVal testInputMap As Object, _
    ByVal isNewSheet As Boolean, _
    ByVal activateGantt As Boolean)

    Dim perfScope As clsPerfScope

    Dim ganttRow As Long
    Dim r As Long
    Dim applyLeftPanelDefaults As Boolean
    Dim dateFormat As String

    Set perfScope = Profiler_BeginScope("PrepareGanttFullLayout", "Gantt Layout")

    applyLeftPanelDefaults = (isNewSheet Or IsGanttSheetLayoutEmpty(wsGantt))
    dateFormat = Settings_GetDateNumberFormat()

    ClearGanttSheetRetainingShapes wsGantt
    SetupStaticLayout wsGantt
    If applyLeftPanelDefaults Then SetupLeftPanelDefaults wsGantt
    SetupTimelineLayout wsGantt, projectStart, totalDays

    WriteLeftPanelRows wsGantt, dataArr, mapWBS, rowCount, dateFormat
    ApplyLeftPanelStyles wsGantt, dataArr, mapWBS, hasChildren, rowCount

    If GetGanttPreserveTestInputs() Then
        RestoreGanttTestInputs wsGantt, testInputMap
    End If

    FinalizeGanttSheet wsGantt, totalDays, rowCount

    If isNewSheet And activateGantt Then
        FreezeGanttAfterFinish wsGantt, rowCount
    End If

End Sub

' Indique qu'une géométrie de formes a été sauvegardée pour une restauration ultérieure.
Public Function Gantt_HasPendingGeometryRepair() As Boolean

    Gantt_HasPendingGeometryRepair = gPendingGanttGeometryRepair

End Function

' Donne le nombre de formes présentes dans l'instantané de réparation, ou zéro en son absence.
Public Function Gantt_PendingGeometryRepairCount() As Long

    If gPendingGanttGeometrySnapshot Is Nothing Then Exit Function
    Gantt_PendingGeometryRepairCount = gPendingGanttGeometrySnapshot.count

End Function

' Rétablit position, taille et visibilité des formes encore présentes à partir de l'instantané, sous garde d'écriture interne. Consomme ensuite la demande, même si une erreur interrompt la restauration.
Public Sub Gantt_RepairPendingGeometryIfNeeded()

    Dim ws As Worksheet
    Dim shapeName As Variant
    Dim geom As Variant
    Dim shp As shape
    Dim oldScreenUpdating As Boolean
    Dim oldInternalWrite As Boolean

    If Not gPendingGanttGeometryRepair Then Exit Sub
    If gPendingGanttGeometrySnapshot Is Nothing Then
        gPendingGanttGeometryRepair = False
        Exit Sub
    End If

    On Error GoTo SafeExit

    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)
    oldScreenUpdating = Application.ScreenUpdating
    oldInternalWrite = GetGanttInternalWrite()

    Application.ScreenUpdating = False
    SetGanttInternalWrite True

    For Each shapeName In gPendingGanttGeometrySnapshot.keys
        Set shp = Nothing
        On Error Resume Next
        Set shp = ws.Shapes(CStr(shapeName))
        On Error GoTo SafeExit

        If Not shp Is Nothing Then
            geom = gPendingGanttGeometrySnapshot(CStr(shapeName))
            shp.left = CDbl(geom(0))
            shp.top = CDbl(geom(1))
            shp.width = CDbl(geom(2))
            shp.height = CDbl(geom(3))
            shp.visible = CLng(geom(4))
        End If
    Next shapeName

SafeExit:
    SetGanttInternalWrite oldInternalWrite
    Application.ScreenUpdating = oldScreenUpdating
    Gantt_ClearPendingGeometryRepair

End Sub

' Photographie la géométrie des formes métier reconnues pour pouvoir réparer leurs déplacements induits par une modification de la feuille.
Public Sub Gantt_CapturePendingGeometryRepair(ByVal ws As Worksheet)

    Dim shp As shape
    Dim shapeName As String
    Dim snapshot As Object

    If ws Is Nothing Then Exit Sub

    Set snapshot = CreateObject("Scripting.Dictionary")

    For Each shp In ws.Shapes
        shapeName = CStr(shp.name)
        If IsGanttGeometryRepairShape(shapeName) Then
            snapshot(shapeName) = Array(CDbl(shp.left), CDbl(shp.top), CDbl(shp.width), CDbl(shp.height), CLng(shp.visible))
        End If
    Next shp

    If snapshot.count > 0 Then
        Set gPendingGanttGeometrySnapshot = snapshot
        gPendingGanttGeometryRepair = True
    Else
        Gantt_ClearPendingGeometryRepair
    End If

End Sub

' Abandonne l'instantané et la demande de réparation géométrique devenue inutile.
Public Sub Gantt_ClearPendingGeometryRepair()

    gPendingGanttGeometryRepair = False
    Set gPendingGanttGeometrySnapshot = Nothing

End Sub

' Délimite les formes à sauvegarder pour la réparation : tâches, jalons, synthèses, dépendances, contraintes et ligne du jour.
Public Function IsGanttGeometryRepairShape(ByVal shapeName As String) As Boolean

    IsGanttGeometryRepairShape = _
           shapeName = "TODAY_LINE" _
        Or left$(shapeName, 5) = "TASK_" _
        Or left$(shapeName, 3) = "MS_" _
        Or left$(shapeName, 4) = "SUM_" _
        Or left$(shapeName, 4) = "DEP_" _
        Or GanttDependencySvg_IsLayerName(shapeName) _
        Or left$(shapeName, 5) = "CSTR_"

End Function

' Reconnaît les noms de formes de rendu actuelles et anciennes que le nettoyage Gantt peut supprimer.
Private Function IsManagedGanttShape(ByVal shapeName As String) As Boolean

    IsManagedGanttShape = _
           shapeName = "TODAY_LINE" _
        Or shapeName = "SCURVE_TODAY_LINE" _
        Or left$(shapeName, 10) = "GANTT_BAR_" _
        Or left$(shapeName, 13) = "GANTT_LINK_H_" _
        Or left$(shapeName, 13) = "GANTT_LINK_V_" _
        Or left$(shapeName, 12) = "GANTT_CP_BAR_" _
        Or left$(shapeName, 15) = "GANTT_TEST_BOX_" _
        Or left$(shapeName, 21) = "GANTT_PROGRESS_TEXT_" _
        Or left$(shapeName, 4) = "SUM_" _
        Or left$(shapeName, 3) = "MS_" _
        Or left$(shapeName, 5) = "TASK_" _
        Or left$(shapeName, 4) = "DEP_" _
        Or GanttDependencySvg_IsLayerName(shapeName) _
        Or left$(shapeName, 5) = "CSTR_"

End Function

' Supprime à rebours les seules formes reconnues comme appartenant au rendu Gantt, en laissant les autres objets de la feuille.
Private Sub DeleteManagedGanttShapes(ByVal wsGantt As Worksheet)

    Dim perfScope As clsPerfScope

    Dim shp As shape
    Dim i As Long

    Set perfScope = Profiler_BeginScope("DeleteManagedGanttShapes", "Shape Delete")

    For i = wsGantt.Shapes.count To 1 Step -1
        Set shp = wsGantt.Shapes(i)
        If IsManagedGanttShape(shp.name) Then
            shp.Delete
        End If
    Next i

End Sub

' Efface valeurs, fusions, fonds et bordures de la zone temporelle existante sans supprimer les formes conservées pour le rendu suivant.
Private Sub ClearGanttRightPaneOnly(ByVal wsGantt As Worksheet)

    Dim perfScope As clsPerfScope

    Dim lastCol As Long

    Set perfScope = Profiler_BeginScope("ClearGanttRightPaneOnly", "Excel Clear")

    lastCol = wsGantt.cells(HEADER_ROW_2, wsGantt.columns.count).End(xlToLeft).column
    If lastCol < FIRST_TIMELINE_COL Then lastCol = FIRST_TIMELINE_COL

    On Error Resume Next
    wsGantt.Range( _
        wsGantt.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), _
        wsGantt.cells(HEADER_ROW_2, lastCol) _
    ).UnMerge
    On Error GoTo 0

    wsGantt.Range( _
        wsGantt.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), _
        wsGantt.cells(wsGantt.rows.count, lastCol) _
    ).ClearContents

    wsGantt.Range( _
        wsGantt.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), _
        wsGantt.cells(wsGantt.rows.count, lastCol) _
    ).Interior.Pattern = xlNone

    wsGantt.Range( _
        wsGantt.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), _
        wsGantt.cells(wsGantt.rows.count, lastCol) _
    ).Borders.LineStyle = xlNone

    Profiler_RecordOperation "DeleteManagedGanttShapes_SkippedForRetainedFull", 1, 0#

End Sub

' Pose le quadrillage pointillé sur le calendrier et les bordures continues sur le panneau gauche de l'étendue calculée.
Private Sub FinalizeGanttSheet(ByVal ws As Worksheet, ByVal totalDays As Long, ByVal rowCount As Long)

    Dim perfScope As clsPerfScope

    Dim lastCol As Long
    Dim lastRow As Long

    Set perfScope = Profiler_BeginScope("FinalizeGanttSheet", "Gantt Layout")

    lastCol = FIRST_TIMELINE_COL + totalDays - 1
    lastRow = FIRST_TASK_ROW + rowCount - 1

    ws.Range(ws.cells(FIRST_TASK_ROW, FIRST_TIMELINE_COL), ws.cells(lastRow, lastCol)).Borders(xlInsideVertical).LineStyle = xlDot
    ws.Range(ws.cells(FIRST_TASK_ROW, FIRST_TIMELINE_COL), ws.cells(lastRow, lastCol)).Borders(xlInsideHorizontal).LineStyle = xlDot

    ws.Range(ws.cells(FIRST_TASK_ROW, 1), ws.cells(lastRow, COL_LOGIC)).Borders.LineStyle = xlContinuous

End Sub

' Retrouve ou crée la feuille GANTT et précise à l'appelant si elle vient d'être ajoutée.
Public Function EnsureGanttSheet(Optional ByRef isNewSheet As Boolean = False) As Worksheet

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("EnsureGanttSheet", "Gantt Layout")

    On Error Resume Next
    Set EnsureGanttSheet = ThisWorkbook.Worksheets(GANTT_SHEET)
    On Error GoTo 0

    If EnsureGanttSheet Is Nothing Then
        Set EnsureGanttSheet = ThisWorkbook.Worksheets.Add(after:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        EnsureGanttSheet.name = GANTT_SHEET
        isNewSheet = True
    Else
        isNewSheet = False
    End If

End Function

' Efface toutes les cellules et toutes les formes de la feuille fournie ; ce nettoyage intégral sert à reconstruire un état vide.
Private Sub ClearGanttSheet(ByVal ws As Worksheet)

    Dim perfScope As clsPerfScope

    Dim shp As shape

    Set perfScope = Profiler_BeginScope("ClearGanttSheet", "Excel Clear")

    For Each shp In ws.Shapes
        shp.Delete
    Next shp

    ws.cells.Clear

End Sub

' Installe le titre et les en-têtes localisés du panneau gauche avec les hauteurs et formats fixes du bandeau, sans dessiner le calendrier.
Private Sub SetupStaticLayout(ByVal ws As Worksheet)

    Dim perfScope As clsPerfScope


    Set perfScope = Profiler_BeginScope("SetupStaticLayout", "Gantt Layout")
    Gantt_SetLanguage Settings_GetOwnerLanguage("GANTT")

    ws.cells(TITLE_ROW, COL_WBS).value = TextCatalog_Get("GANTT.VIEW.TITLE", Gantt_CurrentLanguage())

    ws.Range("A" & HEADER_ROW_2).value = "WBS"
    ws.Range("B" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.TASK_NAME", Gantt_CurrentLanguage())
    ws.Range("C" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.START", Gantt_CurrentLanguage())
    ws.Range("D" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.FINISH", Gantt_CurrentLanguage())
    ws.Range("E" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.TEST_START", Gantt_CurrentLanguage())
    ws.Range("F" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.TEST_FINISH", Gantt_CurrentLanguage())
    ws.Range("G" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.DURATION", Gantt_CurrentLanguage())
    ws.Range("H" & HEADER_ROW_2).value = "%"
    ws.Range("I" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.TEST_PROGRESS", Gantt_CurrentLanguage())
    ws.Range("J" & HEADER_ROW_2).value = TextCatalog_Get("GANTT.COLUMN.LOGIC", Gantt_CurrentLanguage())

    ws.Range(ws.cells(TITLE_ROW, COL_WBS), ws.cells(TITLE_ROW, COL_LOGIC)).font.bold = True
    ws.Range("A" & HEADER_ROW_2 & ":J" & HEADER_ROW_2).font.bold = True

    'Pixel-stable heights.
    'Avoid 20 pt task rows: it can create cumulative visual drift between grid and shapes.
    ws.rows(TITLE_ROW).rowHeight = GANTT_ROW_HEIGHT_HEADER_1
    ws.rows(TOGGLE_ROW_TOP).rowHeight = GANTT_ROW_HEIGHT_HEADER_2
    ws.rows(TOGGLE_ROW_BOTTOM).rowHeight = GANTT_ROW_HEIGHT_HEADER_2
    ws.rows(HEADER_ROW_2).rowHeight = GANTT_ROW_HEIGHT_HEADER_2


    ws.Range("A1:FU3").Interior.color = RGB(255, 255, 255)
    ws.Range("A1:FU3").Borders.LineStyle = xlNone

    ws.Range("A" & HEADER_ROW_2 & ":J" & HEADER_ROW_2).Interior.color = RGB(217, 217, 217)
    ws.Range("A" & HEADER_ROW_2 & ":J" & HEADER_ROW_2).Borders.LineStyle = xlContinuous

End Sub

' Applique les largeurs initiales des colonnes du panneau gauche, dont la largeur calibrée de la logique pour éviter son débordement sur le calendrier à 55 % de zoom.
Private Sub SetupLeftPanelDefaults(ByVal ws As Worksheet)

    ws.columns("A").ColumnWidth = 12
    ws.columns("B").ColumnWidth = 34
    ws.columns("C:F").ColumnWidth = 11
    ws.columns("G").ColumnWidth = 9
    ws.columns("H:I").ColumnWidth = 8

    'Logic column calibrated to avoid text overflow into the timeline at 55% zoom.
    'Measured target: approx. 109 px / Excel width 14.86.
    ws.columns("J").ColumnWidth = 14.86

End Sub

' Choisit le constructeur jour, semaine ou mois selon l'échelle et mémorise la dernière colonne temporelle active.
Private Sub SetupTimelineLayout(ByVal ws As Worksheet, ByVal projectStart As Variant, ByVal slotCount As Long)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("SetupTimelineLayout", "Timeline")

    Select Case GetGanttTimelineScaleMode()
        Case GANTT_SCALE_WEEK
            BuildTimeline_Week ws, projectStart, slotCount
        Case GANTT_SCALE_MONTH
            BuildTimeline_Month ws, projectStart, slotCount
        Case Else
            BuildTimeline_Day ws, projectStart, slotCount
    End Select

    If slotCount > 0 Then
        gTimelineActiveLastColumn = FIRST_TIMELINE_COL + slotCount - 1
    Else
        gTimelineActiveLastColumn = FIRST_TIMELINE_COL
    End If

End Sub

' Efface contenu et formats des cellules en préservant les objets graphiques que le registre pourra réutiliser.
Private Sub ClearGanttSheetRetainingShapes(ByVal ws As Worksheet)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("ClearGanttSheetRetainingShapes", "Excel Clear")

    ws.cells.ClearContents
    ws.cells.ClearFormats

End Sub

' Écrit les jours en bloc, regroupe les mois dans l'en-tête supérieur et grise les week-ends sur la profondeur prévue par ce constructeur.
Private Sub BuildTimeline_Day(ByVal ws As Worksheet, ByVal projectStart As Variant, ByVal totalDays As Long)

    Dim perfScope As clsPerfScope

    Dim i As Long
    Dim currentDate As Date
    Dim currentMonth As Long
    Dim monthStartCol As Long
    Dim lastTimelineCol As Long
    Dim dateValues As Variant
    Dim dateRange As Range
    Dim weekendEndIndex As Long
    Dim timelineValueWrites As Long
    Dim timelineFormatWrites As Long
    Dim timelineWidthWrites As Long
    Dim weekendFormatWrites As Long
    Dim monthHeaderWrites As Long

    Set perfScope = Profiler_BeginScope("BuildTimeline_Day", "Timeline")

    If totalDays < 1 Then Exit Sub

    currentMonth = 0
    monthStartCol = FIRST_TIMELINE_COL
    lastTimelineCol = FIRST_TIMELINE_COL + totalDays - 1

    ReDim dateValues(1 To 1, 1 To totalDays)

    For i = 0 To totalDays - 1
        dateValues(1, i + 1) = CDate(CDbl(projectStart) + i)
    Next i

    Set dateRange = ws.Range(ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL), ws.cells(HEADER_ROW_2, lastTimelineCol))
    dateRange.value = dateValues
    timelineValueWrites = timelineValueWrites + 1

    With dateRange
        .numberFormat = "dd"
        .HorizontalAlignment = xlCenter
    End With
    timelineFormatWrites = timelineFormatWrites + 2

    dateRange.EntireColumn.ColumnWidth = 4
    timelineWidthWrites = timelineWidthWrites + 1

    For i = 0 To totalDays - 1
        currentDate = CDate(CDbl(projectStart) + i)

        If Month(currentDate) <> currentMonth Then
            If i > 0 Then
                With ws.Range(ws.cells(HEADER_ROW_1, monthStartCol), ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL + i - 1))
                    .Merge
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .numberFormat = "@"
                    .value = Gantt_FormatMonthYear(DateSerial(Year(CDate(CDbl(projectStart) + i - 1)), Month(CDate(CDbl(projectStart) + i - 1)), 1))
                    .Interior.color = RGB(191, 191, 191)
                End With
                monthHeaderWrites = monthHeaderWrites + 1
            End If

            currentMonth = Month(currentDate)
            monthStartCol = FIRST_TIMELINE_COL + i
        End If

        If Weekday(currentDate, vbMonday) = 6 Then
            weekendEndIndex = i
            If i + 1 <= totalDays - 1 Then weekendEndIndex = i + 1
            ws.Range(ws.cells(FIRST_TASK_ROW, FIRST_TIMELINE_COL + i), ws.cells(FIRST_TASK_ROW + 500, FIRST_TIMELINE_COL + weekendEndIndex)).Interior.color = RGB(242, 242, 242)
            weekendFormatWrites = weekendFormatWrites + 1
        End If
    Next i

    With ws.Range(ws.cells(HEADER_ROW_1, monthStartCol), ws.cells(HEADER_ROW_1, lastTimelineCol))
        .Merge
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .numberFormat = "@"
        .value = Gantt_FormatMonthYear(DateSerial(Year(CDate(CDbl(projectStart) + totalDays - 1)), Month(CDate(CDbl(projectStart) + totalDays - 1)), 1))
        .Interior.color = RGB(191, 191, 191)
    End With
    monthHeaderWrites = monthHeaderWrites + 1

    ws.Range(ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), ws.cells(HEADER_ROW_2, lastTimelineCol)).Borders.LineStyle = xlContinuous
    timelineFormatWrites = timelineFormatWrites + 1

    Profiler_RecordOperation "BuildTimelineDayValueBlockWrites", timelineValueWrites, 0#
    Profiler_RecordOperation "BuildTimelineDayFormatWrites", timelineFormatWrites, 0#
    Profiler_RecordOperation "BuildTimelineDayWidthWrites", timelineWidthWrites, 0#
    Profiler_RecordOperation "BuildTimelineDayWeekendFormatWrites", weekendFormatWrites, 0#
    Profiler_RecordOperation "BuildTimelineDayMonthHeaderWrites", monthHeaderWrites, 0#

End Sub

' Construit des colonnes espacées de sept jours avec leurs libellés de semaine ISO et regroupe l'en-tête supérieur par année ISO.
Private Sub BuildTimeline_Week(ByVal ws As Worksheet, ByVal projectStart As Variant, ByVal slotCount As Long)

    Dim perfScope As clsPerfScope

    Dim i As Long
    Dim weekStart As Date
    Dim isoYear As Long
    Dim currentYear As Long
    Dim yearStartCol As Long

    Set perfScope = Profiler_BeginScope("BuildTimeline_Week", "Timeline")

    currentYear = 0
    yearStartCol = FIRST_TIMELINE_COL

    For i = 0 To slotCount - 1

        weekStart = CDate(projectStart) + (i * 7)
        isoYear = GetIsoWeekYear(weekStart)

        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).numberFormat = "@"
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).value = GetIsoWeekLabel(weekStart)
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).HorizontalAlignment = xlCenter
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).VerticalAlignment = xlCenter
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).ColumnWidth = 6

        If isoYear <> currentYear Then
            If i > 0 Then
                With ws.Range(ws.cells(HEADER_ROW_1, yearStartCol), ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL + i - 1))
                    .Merge
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .value = CStr(currentYear)
                    .Interior.color = RGB(191, 191, 191)
                End With
            End If

            currentYear = isoYear
            yearStartCol = FIRST_TIMELINE_COL + i
        End If
    Next i

    With ws.Range(ws.cells(HEADER_ROW_1, yearStartCol), ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL + slotCount - 1))
        .Merge
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .value = CStr(currentYear)
        .Interior.color = RGB(191, 191, 191)
    End With

    ws.Range(ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + slotCount - 1)).Borders.LineStyle = xlContinuous

End Sub

' Construit les colonnes mensuelles avec leurs noms localisés et fusionne l'en-tête supérieur par année.
Private Sub BuildTimeline_Month(ByVal ws As Worksheet, ByVal projectStart As Variant, ByVal slotCount As Long)

    Dim perfScope As clsPerfScope

    Dim i As Long
    Dim monthStart As Date
    Dim currentYear As Long
    Dim yearStartCol As Long

    Set perfScope = Profiler_BeginScope("BuildTimeline_Month", "Timeline")

    currentYear = 0
    yearStartCol = FIRST_TIMELINE_COL

    For i = 0 To slotCount - 1

        monthStart = DateAdd("m", i, CDate(projectStart))

        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).numberFormat = "@"
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).value = Gantt_FormatMonthShort(monthStart)
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).HorizontalAlignment = xlCenter
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).VerticalAlignment = xlCenter
        ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + i).ColumnWidth = 8

        If Year(monthStart) <> currentYear Then
            If i > 0 Then
                With ws.Range(ws.cells(HEADER_ROW_1, yearStartCol), ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL + i - 1))
                    .Merge
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .value = CStr(currentYear)
                    .Interior.color = RGB(191, 191, 191)
                End With
            End If

            currentYear = Year(monthStart)
            yearStartCol = FIRST_TIMELINE_COL + i
        End If
    Next i

    With ws.Range(ws.cells(HEADER_ROW_1, yearStartCol), ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL + slotCount - 1))
        .Merge
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .value = CStr(currentYear)
        .Interior.color = RGB(191, 191, 191)
    End With

    ws.Range(ws.cells(HEADER_ROW_1, FIRST_TIMELINE_COL), ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL + slotCount - 1)).Borders.LineStyle = xlContinuous

End Sub

' Prépare les dix valeurs d'une ligne Gantt depuis la WBS, avec les colonnes de test vides et un avancement laissé à la formule pour les tâches LOE.
Private Function BuildLeftPanelRowValues(ByRef dataArr As Variant, ByVal dataRow As Long, ByVal mapWBS As Object) As Variant
    Dim values(1 To 1, 1 To COL_LOGIC) As Variant
    values(1, COL_WBS) = NormalizeWBS(CStr(dataArr(dataRow, mapWBS(VTS_COL_WBS))))
    values(1, COL_TASK) = dataArr(dataRow, mapWBS(VTS_COL_TASK_NAME))
    values(1, COL_START) = dataArr(dataRow, mapWBS(VTS_COL_CALCULATED_START))
    values(1, COL_FINISH) = dataArr(dataRow, mapWBS(VTS_COL_CALCULATED_FINISH))
    values(1, COL_DURATION) = dataArr(dataRow, mapWBS(VTS_COL_CALCULATED_DURATION))
    If Not TaskTypeRules_IsLevelOfEffortRow(dataArr, mapWBS, dataRow, VTS_COL_TASK_TYPE) Then
        If HasValue(dataArr(dataRow, mapWBS(VTS_COL_PROGRESS_PERCENT))) Then
            values(1, COL_PROGRESS) = dataArr(dataRow, mapWBS(VTS_COL_PROGRESS_PERCENT))
        Else
            values(1, COL_PROGRESS) = 0
        End If
    End If
    If mapWBS.exists(VTS_COL_DRIVING_LOGIC) Then values(1, COL_LOGIC) = CStr(dataArr(dataRow, mapWBS(VTS_COL_DRIVING_LOGIC)))
    BuildLeftPanelRowValues = values
End Function


' Projette en bloc le panneau gauche et ses formats, puis écrit pour les seules LOE la formule d'avancement automatique fondée sur les dates affichées et le jour courant.
Private Sub WriteLeftPanelRows(ByVal ws As Worksheet, ByRef dataArr As Variant, ByVal mapWBS As Object, ByVal count As Long, ByVal dateFormat As String)
    Dim perfScope As clsPerfScope, output() As Variant, values As Variant
    Dim r As Long, c As Long, ganttRow As Long, lastRow As Long
    Set perfScope = Profiler_BeginScope("WriteLeftPanelRows", "Excel Bulk Write")
    If count = 0 Then Exit Sub
    ReDim output(1 To count, 1 To COL_LOGIC)
    For r = 1 To count
        values = BuildLeftPanelRowValues(dataArr, r, mapWBS)
        For c = 1 To COL_LOGIC
            output(r, c) = values(1, c)
        Next c
    Next r
    lastRow = FIRST_TASK_ROW + count - 1
    ws.Range(ws.cells(FIRST_TASK_ROW, COL_WBS), ws.cells(lastRow, COL_WBS)).numberFormat = "@"
    ws.Range(ws.cells(FIRST_TASK_ROW, COL_WBS), ws.cells(lastRow, COL_LOGIC)).Value2 = output
    ws.Range(ws.cells(FIRST_TASK_ROW, COL_START), ws.cells(lastRow, COL_TEST_FINISH)).numberFormat = dateFormat
    ws.Range(ws.cells(FIRST_TASK_ROW, COL_PROGRESS), ws.cells(lastRow, COL_TEST_PROGRESS)).numberFormat = "0%"
    ws.rows(CStr(FIRST_TASK_ROW) & ":" & CStr(lastRow)).rowHeight = GANTT_ROW_HEIGHT_TASK
    For r = 1 To count
        If TaskTypeRules_IsLevelOfEffortRow(dataArr, mapWBS, r, VTS_COL_TASK_TYPE) Then
            ganttRow = FIRST_TASK_ROW + r - 1
            ws.cells(ganttRow, COL_PROGRESS).formula = "=IF(OR(C" & ganttRow & "="""",D" & ganttRow & "=""""),0,MAX(0,MIN(1,(TODAY()-C" & ganttRow & "+1)/(D" & ganttRow & "-C" & ganttRow & "+1))))"
        End If
    Next r
    Profiler_RecordOperation "GanttLeftPanelBulkWrites", 1, 0#
    Profiler_RecordOperation "GanttLeftPanelBulkFormats", 4, 0#
End Sub


' Actualise une ligne du panneau gauche, en épargnant les cellules de test si leur conservation est active. Pour une LOE, pose une formule TODAY bornée entre zéro et un à partir des colonnes C et D.
Private Sub WriteLeftPanelRow( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByRef dataArr As Variant, _
    ByVal dataRow As Long, _
    ByVal mapWBS As Object, _
    ByVal dateFormat As String)

    Dim perfScope As clsPerfScope

    Dim logicVal As String
    Dim isLoE As Boolean
    Dim preserveTestInputs As Boolean
    Dim progressVal As Variant
    Dim rowValues As Variant
    Dim coreValues As Variant
    Dim durationProgressValues As Variant
    Dim formulaText As String
    Dim startRef As String
    Dim finishRef As String
    Dim batchWriteCount As Long
    Dim formatWriteCount As Long

    Set perfScope = Profiler_BeginScope("WriteLeftPanelRow", "Excel Cell Write")

    ws.rows(ganttRow).rowHeight = GANTT_ROW_HEIGHT_TASK

    logicVal = ""
    If mapWBS.exists(VTS_COL_DRIVING_LOGIC) Then
        logicVal = CStr(dataArr(dataRow, mapWBS(VTS_COL_DRIVING_LOGIC)))
    End If

    isLoE = TaskTypeRules_IsLevelOfEffortRow(dataArr, mapWBS, dataRow, VTS_COL_TASK_TYPE)
    preserveTestInputs = GetGanttPreserveTestInputs()

    ws.cells(ganttRow, COL_WBS).numberFormat = "@"
    formatWriteCount = formatWriteCount + 1

    If HasValue(dataArr(dataRow, mapWBS(VTS_COL_PROGRESS_PERCENT))) Then
        progressVal = dataArr(dataRow, mapWBS(VTS_COL_PROGRESS_PERCENT))
    Else
        progressVal = 0
    End If

    If isLoE Then
        progressVal = Empty
    End If

    rowValues = BuildLeftPanelRowValues(dataArr, dataRow, mapWBS)
    If preserveTestInputs Then
        ReDim coreValues(1 To 1, 1 To 4)
        Dim c As Long
        For c = 1 To 4
            coreValues(1, c) = rowValues(1, c)
        Next c
        ws.Range(ws.cells(ganttRow, COL_WBS), ws.cells(ganttRow, COL_FINISH)).Value2 = coreValues
        ReDim durationProgressValues(1 To 1, 1 To 2)
        durationProgressValues(1, 1) = rowValues(1, COL_DURATION)
        durationProgressValues(1, 2) = rowValues(1, COL_PROGRESS)
        ws.Range(ws.cells(ganttRow, COL_DURATION), ws.cells(ganttRow, COL_PROGRESS)).Value2 = durationProgressValues
        ws.cells(ganttRow, COL_LOGIC).Value2 = rowValues(1, COL_LOGIC)
        batchWriteCount = batchWriteCount + 3
    Else
        ws.Range(ws.cells(ganttRow, COL_WBS), ws.cells(ganttRow, COL_LOGIC)).Value2 = rowValues
        batchWriteCount = batchWriteCount + 1
    End If

    If isLoE Then

        'Primavera-style LOE progress:
        '- Dynamic with TODAY()
        '- Based on displayed Calculated Start / Calculated Finish in columns C / D
        '- Clamped between 0% and 100%
        '- Formula is written in English/Formula syntax so Excel stores it robustly.
        startRef = "C" & CStr(ganttRow)
        finishRef = "D" & CStr(ganttRow)
        formulaText = _
            "=IF(OR(" & _
                startRef & "=""""," & _
                finishRef & "=""""),0," & _
              "MAX(0,MIN(1,(TODAY()-" & startRef & "+1)/(" & _
                               finishRef & "-" & _
                               startRef & "+1))))"

        ws.cells(ganttRow, COL_PROGRESS).formula = formulaText
        batchWriteCount = batchWriteCount + 1

    End If

    ws.Range(ws.cells(ganttRow, COL_START), ws.cells(ganttRow, COL_TEST_FINISH)).numberFormat = _
        dateFormat
    ws.Range(ws.cells(ganttRow, COL_PROGRESS), ws.cells(ganttRow, COL_TEST_PROGRESS)).numberFormat = "0%"
    formatWriteCount = formatWriteCount + 2

    Profiler_RecordOperation "WriteLeftPanelRowBatchWrites", batchWriteCount, 0#
    Profiler_RecordOperation "WriteLeftPanelRowFormatWrites", formatWriteCount, 0#

End Sub

' Calcule puis applique la présentation d'une ligne selon sa profondeur WBS, son statut de synthèse, ses dates réelles et son type LOE.
Private Sub ApplyRowStyle(ByVal ws As Worksheet, ByVal ganttRow As Long, ByRef dataArr As Variant, ByVal dataRow As Long, ByVal mapWBS As Object, ByVal hasChildren As Object, ByVal calcDrivingMap As Object)

    Dim perfScope As clsPerfScope
    Dim rowStyle As Variant
    Set perfScope = Profiler_BeginScope("ApplyRowStyle", "Excel Format")
    rowStyle = BuildLeftPanelRowStyle(dataArr, dataRow, mapWBS, hasChildren)
    ApplyLeftPanelStyleRange ws, ganttRow, ganttRow, rowStyle
End Sub


' Déduit en mémoire le retrait du nom et les indicateurs de style utiles au panneau gauche, sans modifier la feuille.
Private Function BuildLeftPanelRowStyle(ByRef dataArr As Variant, ByVal dataRow As Long, ByVal mapWBS As Object, ByVal hasChildren As Object) As Variant

    Dim wbs As String
    Dim levelCount As Long
    Dim isLeaf As Boolean
    Dim hasActual As Boolean
    Dim isLoE As Boolean

    wbs = NormalizeWBS(CStr(dataArr(dataRow, mapWBS(VTS_COL_WBS))))
    levelCount = WBSLevel(wbs)
    isLeaf = Not hasChildren.exists(wbs)
    isLoE = TaskTypeRules_IsLevelOfEffortRow(dataArr, mapWBS, dataRow, VTS_COL_TASK_TYPE)

    hasActual = False
    If mapWBS.exists(VTS_COL_ACTUAL_START) Then
        If HasValue(dataArr(dataRow, mapWBS(VTS_COL_ACTUAL_START))) Then hasActual = True
    End If
    If mapWBS.exists(VTS_COL_ACTUAL_FINISH) Then
        If HasValue(dataArr(dataRow, mapWBS(VTS_COL_ACTUAL_FINISH))) Then hasActual = True
    End If

    BuildLeftPanelRowStyle = Array(WorksheetFunction.Min(levelCount - 1, 15), isLeaf, hasActual, isLoE)
End Function


' Applique à un groupe de lignes le retrait, le style de synthèse et la coloration des saisies de test correspondant à un même profil.
Private Sub ApplyLeftPanelStyleRange(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal rowStyle As Variant)
    ws.Range(ws.cells(firstRow, COL_TASK), ws.cells(lastRow, COL_TASK)).IndentLevel = CLng(rowStyle(0))
    If Not CBool(rowStyle(1)) Then
        With ws.Range(ws.cells(firstRow, 1), ws.cells(lastRow, COL_LOGIC))
            .font.bold = True
            .Interior.color = RGB(248, 248, 248)
        End With
    End If
    ApplyTestCellColoring ws, firstRow, CBool(rowStyle(1)), CBool(rowStyle(2)), CBool(rowStyle(3)), lastRow
    Profiler_RecordCounter "GanttLeftPanelStyleBatches", 1
End Sub


' Regroupe les lignes consécutives de même profil pour appliquer leurs styles par plages plutôt que ligne par ligne.
Private Sub ApplyLeftPanelStyles(ByVal ws As Worksheet, ByRef dataArr As Variant, ByVal mapWBS As Object, ByVal hasChildren As Object, ByVal count As Long)
    Dim scope As clsPerfScope, rowStyle As Variant, previousStyle As Variant
    Dim r As Long, firstRow As Long, key As String, previousKey As String
    Set scope = Profiler_BeginScope("ApplyLeftPanelStyles", "Excel Bulk Format")
    If count < 1 Then Exit Sub
    firstRow = FIRST_TASK_ROW
    For r = 1 To count
        rowStyle = BuildLeftPanelRowStyle(dataArr, r, mapWBS, hasChildren)
        key = CStr(rowStyle(0)) & "|" & CStr(rowStyle(1)) & "|" & CStr(rowStyle(2)) & "|" & CStr(rowStyle(3))
        If r > 1 And key <> previousKey Then
            ApplyLeftPanelStyleRange ws, firstRow, FIRST_TASK_ROW + r - 2, previousStyle
            firstRow = FIRST_TASK_ROW + r - 1
        End If
        previousStyle = rowStyle
        previousKey = key
    Next r
    ApplyLeftPanelStyleRange ws, firstRow, FIRST_TASK_ROW + count - 1, previousStyle
End Sub

' Repose uniquement les bordures pointillées de la zone temporelle, y compris lorsque l'étendue demandée est vide.
Private Sub FinalizeGanttSheet_DisplayOnly(ByVal wsGantt As Worksheet, ByVal totalDays As Long, ByVal rowCount As Long)

    Dim lastCol As Long
    Dim lastRow As Long

    lastCol = FIRST_TIMELINE_COL + totalDays - 1
    lastRow = FIRST_TASK_ROW + rowCount - 1

    If lastCol < FIRST_TIMELINE_COL Then lastCol = FIRST_TIMELINE_COL
    If lastRow < FIRST_TASK_ROW Then lastRow = FIRST_TASK_ROW

    wsGantt.Range(wsGantt.cells(HEADER_ROW_2, FIRST_TIMELINE_COL), wsGantt.cells(lastRow, lastCol)).Borders(xlInsideVertical).LineStyle = xlDot
    wsGantt.Range(wsGantt.cells(FIRST_TASK_ROW, FIRST_TIMELINE_COL), wsGantt.cells(lastRow, lastCol)).Borders(xlInsideHorizontal).LineStyle = xlDot

End Sub

' Déduit la profondeur hiérarchique d'une WBS en comptant ses segments ; une valeur vide est traitée comme un premier niveau.
Private Function WBSLevel(ByVal wbs As String) As Long

    If Trim$(wbs) = "" Then
        WBSLevel = 1
    Else
        WBSLevel = UBound(Split(wbs, ".")) + 1
    End If

End Function

' Active la feuille et fige les volets à la première ligne de tâche après la colonne de fin, en utilisant la fenêtre Excel active.
Private Sub FreezeGanttAfterFinish(ByVal ws As Worksheet, ByVal rowCount As Long)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("FreezeGanttAfterFinish", "Gantt Layout")

    ws.Activate
    activeWindow.FreezePanes = False
    ws.cells(FIRST_TASK_ROW, COL_TEST_START).Select
    activeWindow.FreezePanes = True

End Sub

' Détecte une surface non initialisée à partir de trois cellules repères du titre et des en-têtes ; ne contrôle pas l'intégralité du rendu.
Public Function IsGanttSheetLayoutEmpty(ByVal ws As Worksheet) As Boolean

    If ws Is Nothing Then
        IsGanttSheetLayoutEmpty = True
    Else
        IsGanttSheetLayoutEmpty = (Trim$(CStr(ws.cells(TITLE_ROW, COL_WBS).value)) = "" And _
                                   Trim$(CStr(ws.cells(HEADER_ROW_2, COL_WBS).value)) = "" And _
                                   Trim$(CStr(ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL).value)) = "")
    End If

End Function


' Vérifie qu'un premier en-tête temporel est physiquement présent avant de considérer le calendrier comme matérialisé.
Public Function GanttTimeline_HasPhysicalHeader(ByVal ws As Worksheet) As Boolean

    If ws Is Nothing Then Exit Function
    GanttTimeline_HasPhysicalHeader = _
        (Len(Trim$(CStr(ws.cells(HEADER_ROW_2, FIRST_TIMELINE_COL).Value2))) > 0)

End Function


' Recherche au moins une WBS dans l'étendue de tâches attendue ; les en-têtes seuls, qui peuvent survivre à une remise à zéro, ne suffisent pas.
Public Function GanttLayout_HasPhysicalTaskProjection(ByVal ws As Worksheet, ByVal rowCount As Long) As Boolean

    If ws Is Nothing Or rowCount < 1 Then Exit Function
    ' Static headers survive reset; task identifiers prove the left projection exists.
    GanttLayout_HasPhysicalTaskProjection = _
        (Application.WorksheetFunction.CountA(ws.Range( _
            ws.cells(FIRST_TASK_ROW, COL_WBS), _
            ws.cells(FIRST_TASK_ROW + rowCount - 1, COL_WBS))) > 0)

End Function


' Compare en bloc les WBS, noms et dates affichés aux données normales fournies ; ne vérifie ni les autres colonnes ni les formes.
Public Function GanttLayout_IsNormalTaskProjectionCurrent( _
    ByVal ws As Worksheet, ByRef dataArr As Variant, ByVal mapWBS As Object) As Boolean

    Dim displayed As Variant
    Dim r As Long, c As Long, sourceColumn As Long

    If ws Is Nothing Then Exit Function
    displayed = ws.Range(ws.cells(FIRST_TASK_ROW, COL_WBS), _
        ws.cells(FIRST_TASK_ROW + UBound(dataArr, 1) - 1, COL_FINISH)).Value2
    For r = 1 To UBound(dataArr, 1)
        If CStr(displayed(r, COL_WBS)) <> NormalizeWBS(CStr(dataArr(r, mapWBS(VTS_COL_WBS)))) Then Exit Function
        If CStr(displayed(r, COL_TASK)) <> CStr(dataArr(r, mapWBS(VTS_COL_TASK_NAME))) Then Exit Function
        For c = COL_START To COL_FINISH
            If c = COL_START Then
                sourceColumn = mapWBS(VTS_COL_CALCULATED_START)
            Else
                sourceColumn = mapWBS(VTS_COL_CALCULATED_FINISH)
            End If
            If HasValue(displayed(r, c)) <> HasValue(dataArr(r, sourceColumn)) Then Exit Function
            If HasValue(displayed(r, c)) Then
                If CDbl(displayed(r, c)) <> CDbl(dataArr(r, sourceColumn)) Then Exit Function
            End If
        Next c
    Next r
    GanttLayout_IsNormalTaskProjectionCurrent = True

End Function

' Active le Gantt et laisse éventuellement Excel traiter ses messages avant le dessin ; ne fait rien si l'activation est interdite.
Public Sub EnsureGanttVisualLayoutReadyBeforeDrawing(ByVal ws As Worksheet, Optional ByVal allowActivation As Boolean = True, Optional ByVal allowDoEvents As Boolean = True)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("EnsureGanttVisualLayoutReadyBeforeDrawing", "Gantt Layout")

    If ws Is Nothing Then Exit Sub

    If Not allowActivation Then Exit Sub

    ws.Activate
    If allowDoEvents Then DoEvents

End Sub

' Convertit une saisie numérique positive supérieure à un en pourcentage et applique son format ; conserve les valeurs déjà exprimées entre zéro et un.
Public Sub NormalizeGanttTestPercentCell(ByVal cell As Range)

    Dim rawVal As Variant
    Dim pctVal As Double

    rawVal = cell.value

    If Trim$(CStr(rawVal)) = "" Then Exit Sub
    If Not IsNumeric(rawVal) Then Exit Sub

    pctVal = CDbl(rawVal)

    If pctVal < 0 Then Exit Sub

    If pctVal <= 1 Then
        cell.value = pctVal
    Else
        cell.value = pctVal / 100#
    End If

    cell.numberFormat = "0%"

End Sub

' Met en évidence les saisies de test des tâches feuilles avec une nuance selon les dates réelles. Ne colore ni les synthèses ni le pourcentage LOE, calculé automatiquement.
Private Sub ApplyTestCellColoring( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal isLeaf As Boolean, _
    ByVal hasActual As Boolean, _
    Optional ByVal isLoE As Boolean = False, _
    Optional ByVal lastRow As Long = 0)

    Dim colStart As Long
    Dim colFinish As Long
    Dim colProgress As Long
    Dim rngDates As Range
    Dim rngProgress As Range

    colStart = 5
    colFinish = 6
    colProgress = 9

    If lastRow = 0 Then lastRow = rowIndex
    Set rngDates = ws.Range(ws.cells(rowIndex, colStart), ws.cells(lastRow, colFinish))

    Set rngProgress = ws.Range(ws.cells(rowIndex, colProgress), ws.cells(lastRow, colProgress))

    If Not isLeaf Then
        rngDates.Interior.Pattern = xlNone
        rngProgress.Interior.Pattern = xlNone
        Exit Sub
    End If

    rngDates.Interior.Pattern = xlSolid

    If hasActual Then
        rngDates.Interior.color = RGB(255, 255, 204)
    Else
        rngDates.Interior.color = RGB(255, 255, 153)
    End If

    If isLoE Then
        'LOE progress is calculated automatically from dates.
        'Do not invite manual Test % input visually.
        rngProgress.Interior.Pattern = xlNone
    Else
        rngProgress.Interior.Pattern = xlSolid

        If hasActual Then
            rngProgress.Interior.color = RGB(255, 255, 204)
        Else
            rngProgress.Interior.color = RGB(255, 255, 153)
        End If
    End If

End Sub

' Vide les trois colonnes de test présentes et renvoie le nombre de cellules renseignées effacées, en rétablissant les gardes et états Excel de l'appelant.
Public Function GanttSheetLayout_ClearTestInputs() As Long

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim oldInternalWrite As Boolean
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean
    Dim stateCaptured As Boolean
    Dim testRange As Range

    On Error GoTo SafeExit

    oldInternalWrite = GetGanttInternalWrite()
    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    stateCaptured = True

    SetGanttInternalWrite True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)
    On Error GoTo SafeExit

    If ws Is Nothing Then GoTo SafeExit

    lastRow = GetLastGanttRow(ws)
    If lastRow < FIRST_TASK_ROW Then GoTo SafeExit

    Set testRange = ws.Range(ws.cells(FIRST_TASK_ROW, COL_TEST_START), ws.cells(lastRow, COL_TEST_START))
    GanttSheetLayout_ClearTestInputs = _
        GanttSheetLayout_ClearTestInputs + GanttSheetLayout_ClearInputRange(testRange)

    Set testRange = ws.Range(ws.cells(FIRST_TASK_ROW, COL_TEST_FINISH), ws.cells(lastRow, COL_TEST_FINISH))
    GanttSheetLayout_ClearTestInputs = _
        GanttSheetLayout_ClearTestInputs + GanttSheetLayout_ClearInputRange(testRange)

    Set testRange = ws.Range(ws.cells(FIRST_TASK_ROW, COL_TEST_PROGRESS), ws.cells(lastRow, COL_TEST_PROGRESS))
    GanttSheetLayout_ClearTestInputs = _
        GanttSheetLayout_ClearTestInputs + GanttSheetLayout_ClearInputRange(testRange)

SafeExit:
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEvents
        SetGanttInternalWrite oldInternalWrite
    End If

End Function

' Délègue au service de simulation le retour à l'état normal du Gantt.
Public Sub Gantt_Clear_Test_State()
    GanttSimulation_ResetToNormal False
End Sub


' Fournit au tutoriel une zone de huit lignes et vingt et une colonnes temporelles seulement si le calendrier existe et qu'aucun rendu différé n'est en attente.
Public Function GanttLayout_TutorialTimelineTarget() As Range
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("GANTT")
    If GanttDeferredRender_IsPending() Then Exit Function
    If Not GanttTimeline_HasPhysicalHeader(ws) Then Exit Function
    Set GanttLayout_TutorialTimelineTarget = ws.Range( _
        ws.cells(FIRST_TASK_ROW, FIRST_TIMELINE_COL), _
        ws.cells(FIRST_TASK_ROW + 7, FIRST_TIMELINE_COL + 20))
End Function


' Fournit au tutoriel la zone des saisies de test de cinq lignes lorsque le calendrier est disponible et non en attente de rendu.
Public Function GanttLayout_TutorialTestTarget() As Range
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("GANTT")
    If GanttDeferredRender_IsPending() Then Exit Function
    If Not GanttTimeline_HasPhysicalHeader(ws) Then Exit Function
    Set GanttLayout_TutorialTestTarget = ws.Range( _
        ws.cells(FIRST_TASK_ROW, COL_TEST_START), _
        ws.cells(FIRST_TASK_ROW + 4, COL_TEST_PROGRESS))
End Function


' Désigne le bandeau de commandes au-dessus des en-têtes pour le tutoriel si le calendrier possède un en-tête physique.
Public Function GanttLayout_TutorialControlsTarget() As Range
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("GANTT")
    If Not GanttTimeline_HasPhysicalHeader(ws) Then Exit Function
    Set GanttLayout_TutorialControlsTarget = ws.Range( _
        ws.cells(1, COL_WBS), ws.cells(HEADER_ROW_1 - 1, COL_LOGIC))
End Function

' Compte puis efface le contenu d'une plage de saisie non vide, sans toucher à sa mise en forme.
Private Function GanttSheetLayout_ClearInputRange(ByVal targetRange As Range) As Long

    If targetRange Is Nothing Then Exit Function
    If Application.WorksheetFunction.CountA(targetRange) = 0 Then Exit Function

    GanttSheetLayout_ClearInputRange = _
        CLng(Application.WorksheetFunction.CountA(targetRange))
    targetRange.ClearContents

End Function


