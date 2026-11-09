Attribute VB_Name = "mod_GanttRenderer"
Option Explicit

' Nom et mission : mod_GanttRenderer transforme les données affichables en barres, jalons, synthèses et avancement du Gantt.
' Responsabilité : choisir les représentations de tâches, leurs couleurs et leur géométrie temporelle ; préparer aussi les mises à jour limitées au style analytique.
' Entrées : tableau WBS, hiérarchie, résultats normaux et simulés par ID, échelle temporelle et éventuel ensemble de lignes concernées.
' Sorties : descriptions de formes soumises au registre, libellés de synthèse et couleurs d'avancement ou de chemin analytique.
' Interactions : GanttLive choisit les valeurs affichées ; la projection temporelle fournit les coordonnées ; le registre réconcilie les formes et le profileur compte le travail.
' Limites : ne recalcule pas le planning et ne dessine pas les dépendances SVG ; les textes de synthèse restent gérés directement ici, tandis que les autres formes passent par le registre commun.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Construit le rendu Excel du composant a partir de donnees deja preparees.
' Ne decide pas les donnees metier a calculer.
'
' EN
' Builds the component's Excel rendering from prepared data.
' Does not decide business data to calculate.
'
' CONTRATS / CONTRACTS : ShouldRenderTaskInCurrentView, DrawGanttShapes, ShouldDrawCompactTaskMarker, DrawTodayLine, ShouldHighlightGanttAnalyticsPath, GetTaskBaseColor, GetProgressFillColor, GanttHierarchy_BuildLeafCompletionByAncestor
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const WBS_SHEET As String = "WBS"
Private Const WBS_TABLE As String = "tbl_WBS"
Private Const CALC_SHEET As String = "CALC"
Private Const CALC_TABLE As String = "tbl_CALC"

Private Const FIRST_TIMELINE_COL As Long = 11
Private Const HEADER_ROW_1 As Long = 3
Private Const HEADER_ROW_2 As Long = 4
Private Const FIRST_TASK_ROW As Long = 5
Private Const COL_WBS As Long = 1
Private Const COL_TASK As Long = 2

Private Const COLOR_TASK_BLUE As Long = 12874308
Private Const COLOR_TASK_CRITICAL As Long = 192
Private Const COLOR_PROGRESS_GREEN As Long = 4699504
Public Const COLOR_PROGRESS_ORANGE As Long = 3248093

Private Const GANTT_VIEW_DETAIL As String = "DETAIL"
Private Const GANTT_VIEW_SUMMARY As String = "SUMMARY"
Private Const GANTT_ANALYTICS_PATH_NONE As String = "NONE"
Private Const GANTT_ANALYTICS_PATH_CP As String = "CP"
Private Const GANTT_ANALYTICS_PATH_LP As String = "LP"

Private Const LINK_STUB As Double = 6
Private Const LINK_MIN_CHANNEL_GAP As Double = 4
Private Const LINK_EDGE_PADDING As Double = 8
Private Const LINK_ANCHOR_START As String = "START"
Private Const LINK_ANCHOR_FINISH As String = "FINISH"

' Admet un intervalle d'affichage seulement si ses deux dates sont présentes et si la fin n'est pas antérieure au début.
Private Function IsValidDisplayRange(ByVal startVal As Variant, ByVal finishVal As Variant) As Boolean

    If Not HasValue(startVal) Then Exit Function
    If Not HasValue(finishVal) Then Exit Function

    IsValidDisplayRange = (CDbl(finishVal) >= CDbl(startVal))

End Function

' Autorise le dessin dès que l'intervalle de dates est valide ; le paramètre de synthèse n'ajoute ici aucun filtre de vue.
Public Function ShouldRenderTaskInCurrentView( _
    ByVal isParent As Boolean, _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant) As Boolean

    ShouldRenderTaskInCurrentView = IsValidDisplayRange(startVal, finishVal)

End Function

' Prépare l'état d'achèvement des synthèses et dessine les lignes demandées, ou toutes les lignes en l'absence de sélection, par le même dessinateur unitaire.
Public Sub DrawGanttShapes( _
    ByVal ws As Worksheet, _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal hasChildren As Object, _
    ByVal projectStart As Variant, _
    ByVal totalDays As Long, _
    ByVal baseById As Object, _
    ByVal testById As Object, _
    ByVal isTestMode As Boolean, _
    Optional ByVal affectedIds As Variant, _
    Optional ByVal affectedRows As Variant)

    Dim perfScope As clsPerfScope
    Dim r As Long
    Dim rowCount As Long
    Dim ganttRow As Long
    Dim wbs As String
    Dim idVal As String
    Dim rawStartVal As Variant
    Dim rawFinishVal As Variant
    Dim renderStartVal As Variant
    Dim renderFinishVal As Variant
    Dim rawDurationDays As Long
    Dim progressVal As Double
    Dim isCritical As Boolean
    Dim hasDelta As Boolean
    Dim isParent As Boolean
    Dim isLoE As Boolean
    Dim isMilestone As Boolean
    Dim parentCompleteMap As Object
    Dim useFilter As Boolean
    Dim useRows As Boolean
    Dim filteredRows As Long
    Dim rowKeys As Variant
    Dim loopIndex As Long

    Set perfScope = Profiler_BeginScope("DrawGanttShapes", "Shape Render")

    rowCount = UBound(dataArr, 1)
    useFilter = IsObject(affectedIds)
    useRows = IsObject(affectedRows)
    Set parentCompleteMap = GanttHierarchy_BuildLeafCompletionByAncestorForRows(dataArr, mapWBS, affectedRows)

    If useRows Then
        rowKeys = affectedRows.keys
        Profiler_RecordOperation "GanttProjectedRowsFromChangeSet", affectedRows.count, 0#
        For loopIndex = LBound(rowKeys) To UBound(rowKeys)
            r = CLng(rowKeys(loopIndex))
            If r >= 1 And r <= rowCount Then
                DrawGanttShapeRow ws, dataArr, mapWBS, hasChildren, projectStart, totalDays, _
                    baseById, testById, isTestMode, parentCompleteMap, affectedIds, r, filteredRows
            End If
        Next loopIndex
    Else
        For r = 1 To rowCount
            DrawGanttShapeRow ws, dataArr, mapWBS, hasChildren, projectStart, totalDays, _
                baseById, testById, isTestMode, parentCompleteMap, affectedIds, r, filteredRows
        Next r
    End If

    If useFilter Then Profiler_RecordOperation "GanttLocalTaskRowsRendered", filteredRows, 0#

End Sub


' Choisit les dates normales ou simulées puis la représentation adaptée : synthèse, jalon, marqueur compact ou barre. Applique avancement, chemin analytique et différence de simulation sans recalculer les dates.
Private Sub DrawGanttShapeRow( _
    ByVal ws As Worksheet, _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal hasChildren As Object, _
    ByVal projectStart As Variant, _
    ByVal totalDays As Long, _
    ByVal baseById As Object, _
    ByVal testById As Object, _
    ByVal isTestMode As Boolean, _
    ByVal parentCompleteMap As Object, _
    ByVal affectedIds As Variant, _
    ByVal r As Long, _
    ByRef filteredRows As Long)

    Dim ganttRow As Long
    Dim wbs As String
    Dim idVal As String
    Dim rawStartVal As Variant
    Dim rawFinishVal As Variant
    Dim renderStartVal As Variant
    Dim renderFinishVal As Variant
    Dim rawDurationDays As Long
    Dim progressVal As Double
    Dim isCritical As Boolean
    Dim hasDelta As Boolean
    Dim isParent As Boolean
    Dim isLoE As Boolean
    Dim isMilestone As Boolean

    ganttRow = FIRST_TASK_ROW + r - 1
    wbs = NormalizeWBS(CStr(dataArr(r, mapWBS(VTS_COL_WBS))))
    idVal = Trim$(CStr(dataArr(r, mapWBS(VTS_COL_ID))))

    If IsObject(affectedIds) Then
        If Not affectedIds.exists(idVal) Then Exit Sub
        filteredRows = filteredRows + 1
    End If

    rawStartVal = GanttLive_GetDisplayStart(idVal, baseById, testById, isTestMode)
    rawFinishVal = GanttLive_GetDisplayFinish(idVal, baseById, testById, isTestMode)

    renderStartVal = GetRenderStartForCurrentScale(rawStartVal)
    renderFinishVal = GetRenderFinishForCurrentScale(rawFinishVal)

    isParent = hasChildren.exists(wbs)
    isMilestone = TaskTypeRules_IsMilestoneRow(dataArr, mapWBS, r, VTS_COL_TASK_TYPE)
    isLoE = TaskTypeRules_IsLevelOfEffortRow(dataArr, mapWBS, r, VTS_COL_TASK_TYPE)

    If Not ShouldRenderTaskInCurrentView(isParent, renderStartVal, renderFinishVal) Then Exit Sub
    If Not HasValue(rawStartVal) Or Not HasValue(rawFinishVal) Then Exit Sub
    If Not HasValue(renderStartVal) Or Not HasValue(renderFinishVal) Then Exit Sub

    rawDurationDays = CLng(CDbl(rawFinishVal) - CDbl(rawStartVal) + 1)

    If isLoE Then
        progressVal = GetLoEProgressFromToday(rawStartVal, rawFinishVal)
    ElseIf HasValue(GanttLive_GetDisplayProgress(idVal, baseById, testById, isTestMode)) Then
        progressVal = CDbl(GanttLive_GetDisplayProgress(idVal, baseById, testById, isTestMode))
    Else
        progressVal = 0#
    End If

    isCritical = ShouldHighlightGanttAnalyticsPath(dataArr, mapWBS, r, idVal, testById, isTestMode)

    If isTestMode Then hasDelta = GanttLive_HasRenderableTestDelta(idVal, baseById, testById)

    If isParent Then
        DrawSummaryBar ws, ganttRow, projectStart, rawStartVal, rawFinishVal, isCritical, totalDays, _
            "SUM_" & CStr(r), Trim$(CStr(dataArr(r, mapWBS(VTS_COL_TASK_NAME)))), hasDelta, _
            ParentIsCompleteFromMap(wbs, parentCompleteMap)
    ElseIf isMilestone Then
        DrawMilestone ws, ganttRow, projectStart, rawStartVal, progressVal, isCritical, totalDays, "MS_" & CStr(r), hasDelta
    ElseIf ShouldDrawCompactTaskMarker(ws, ganttRow, projectStart, rawStartVal, rawFinishVal, rawDurationDays, isLoE) Then
        DrawSingleWeekTask ws, ganttRow, projectStart, rawStartVal, progressVal, isCritical, totalDays, _
            "TASK_" & CStr(r), hasDelta, rawFinishVal
    Else
        DrawTaskBar ws, ganttRow, projectStart, rawStartVal, rawFinishVal, progressVal, isCritical, totalDays, _
            "TASK_" & CStr(r), hasDelta, rawStartVal, rawFinishVal, isLoE
    End If

End Sub


' Vérifie tout le lot avant la première écriture de couleur, puis recolore les formes décrites dans le registre. Une forme existante sans description oblige l'appelant à reprendre un autre chemin avant toute écriture de ce lot.
Public Function GanttRenderer_ApplyAnalyticsStyleOnlyRecords( _
    ByVal ws As Worksheet, _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal hasChildren As Object, _
    ByVal baseById As Object, _
    ByVal testById As Object, _
    ByVal isTestMode As Boolean, _
    ByVal changedRows As Object) As Boolean

    Dim perfScope As clsPerfScope
    Dim parentCompleteMap As Object
    Dim rowKeys As Variant
    Dim key As Variant
    Dim r As Long
    Dim wbs As String
    Dim idVal As String
    Dim isParent As Boolean
    Dim isMilestone As Boolean
    Dim isCritical As Boolean
    Dim progressVal As Double
    Dim rawStartVal As Variant
    Dim rawFinishVal As Variant
    Dim fillColor As Long
    Dim lineColor As Long
    Dim shapeName As String
    Dim logicalTargets As Long
    Dim stylesExpected As Long
    Dim stylesApplied As Long
    Dim stylesUnavailable As Long
    Dim noPhysicalTargets As Long

    Set perfScope = Profiler_BeginScope("GanttRenderer_ApplyAnalyticsStyleOnlyRecords", "Gantt Style")
    If ws Is Nothing Then Exit Function
    If changedRows Is Nothing Then Exit Function

    rowKeys = changedRows.keys

    ' Validate the whole style-only batch before the first physical write. A
    ' missing canonical record for an existing Shape must fall back atomically.
    For Each key In rowKeys
        r = CLng(key)
        If r < 1 Or r > UBound(dataArr, 1) Then GoTo NextPreflightRow

        wbs = NormalizeWBS(CStr(dataArr(r, mapWBS(VTS_COL_WBS))))
        isParent = hasChildren.exists(wbs)
        isMilestone = TaskTypeRules_IsMilestoneRow(dataArr, mapWBS, r, VTS_COL_TASK_TYPE)

        If isParent Then
            shapeName = "SUM_" & CStr(r) & "_H"
            logicalTargets = logicalTargets + 1
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                stylesExpected = stylesExpected + 1
            ElseIf GanttShapeRegistry_CanApplyStyleOnlyRecord(ws, shapeName) Then
                noPhysicalTargets = noPhysicalTargets + 1
            Else
                stylesUnavailable = stylesUnavailable + 1
            End If

            shapeName = "SUM_" & CStr(r) & "_L"
            logicalTargets = logicalTargets + 1
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                stylesExpected = stylesExpected + 1
            ElseIf GanttShapeRegistry_CanApplyStyleOnlyRecord(ws, shapeName) Then
                noPhysicalTargets = noPhysicalTargets + 1
            Else
                stylesUnavailable = stylesUnavailable + 1
            End If

            shapeName = "SUM_" & CStr(r) & "_R"
            logicalTargets = logicalTargets + 1
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                stylesExpected = stylesExpected + 1
            ElseIf GanttShapeRegistry_CanApplyStyleOnlyRecord(ws, shapeName) Then
                noPhysicalTargets = noPhysicalTargets + 1
            Else
                stylesUnavailable = stylesUnavailable + 1
            End If
        ElseIf isMilestone Then
            shapeName = "MS_" & CStr(r)
            logicalTargets = logicalTargets + 1
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                stylesExpected = stylesExpected + 1
            ElseIf GanttShapeRegistry_CanApplyStyleOnlyRecord(ws, shapeName) Then
                noPhysicalTargets = noPhysicalTargets + 1
            Else
                stylesUnavailable = stylesUnavailable + 1
            End If
        Else
            shapeName = "TASK_" & CStr(r)
            logicalTargets = logicalTargets + 1
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                stylesExpected = stylesExpected + 1
            ElseIf GanttShapeRegistry_CanApplyStyleOnlyRecord(ws, shapeName) Then
                noPhysicalTargets = noPhysicalTargets + 1
            Else
                stylesUnavailable = stylesUnavailable + 1
            End If
        End If

NextPreflightRow:
    Next key

    Profiler_RecordOperation "GanttStyleOnlyLogicalTargets", logicalTargets, 0#
    Profiler_RecordOperation "GanttStyleOnlyRecordsExpected", stylesExpected, 0#
    Profiler_RecordOperation "GanttStyleOnlyNoPhysicalTarget", noPhysicalTargets, 0#
    Profiler_RecordOperation "GanttStyleOnlyRecordsUnavailable", stylesUnavailable, 0#
    If stylesUnavailable > 0 Then Exit Function

    Set parentCompleteMap = GanttHierarchy_BuildLeafCompletionByAncestorForRows(dataArr, mapWBS, changedRows)

    For Each key In rowKeys
        r = CLng(key)
        If r < 1 Or r > UBound(dataArr, 1) Then GoTo NextRow

        wbs = NormalizeWBS(CStr(dataArr(r, mapWBS(VTS_COL_WBS))))
        idVal = Trim$(CStr(dataArr(r, mapWBS(VTS_COL_ID))))
        isParent = hasChildren.exists(wbs)
        isMilestone = TaskTypeRules_IsMilestoneRow(dataArr, mapWBS, r, VTS_COL_TASK_TYPE)
        isCritical = ShouldHighlightGanttAnalyticsPath(dataArr, mapWBS, r, idVal, testById, isTestMode)

        rawStartVal = GanttLive_GetDisplayStart(idVal, baseById, testById, isTestMode)
        rawFinishVal = GanttLive_GetDisplayFinish(idVal, baseById, testById, isTestMode)

        progressVal = 0#
        If HasValue(GanttLive_GetDisplayProgress(idVal, baseById, testById, isTestMode)) Then
            progressVal = CDbl(GanttLive_GetDisplayProgress(idVal, baseById, testById, isTestMode))
        End If

        If isParent Then
            lineColor = GetSummaryLineColor(isCritical, ParentIsCompleteFromMap(wbs, parentCompleteMap))
            shapeName = "SUM_" & CStr(r) & "_H"
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                If GanttShapeRegistry_ApplyStyleOnlyRecord(ws, shapeName, Empty, lineColor) Then stylesApplied = stylesApplied + 1
            End If
            shapeName = "SUM_" & CStr(r) & "_L"
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                If GanttShapeRegistry_ApplyStyleOnlyRecord(ws, shapeName, Empty, lineColor) Then stylesApplied = stylesApplied + 1
            End If
            shapeName = "SUM_" & CStr(r) & "_R"
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                If GanttShapeRegistry_ApplyStyleOnlyRecord(ws, shapeName, Empty, lineColor) Then stylesApplied = stylesApplied + 1
            End If
        ElseIf isMilestone Then
            fillColor = GetTaskBaseColor(isCritical)
            If progressVal >= 1 Then fillColor = COLOR_PROGRESS_GREEN
            shapeName = "MS_" & CStr(r)
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                If GanttShapeRegistry_ApplyStyleOnlyRecord(ws, shapeName, fillColor, Empty) Then stylesApplied = stylesApplied + 1
            End If
        Else
            fillColor = GetTaskBaseColor(isCritical)
            If progressVal >= 1 Then fillColor = COLOR_PROGRESS_GREEN
            shapeName = "TASK_" & CStr(r)
            If GanttShapeRegistry_HasCanonicalRecord(shapeName) Then
                If GanttShapeRegistry_ApplyStyleOnlyRecord(ws, shapeName, fillColor, Empty) Then stylesApplied = stylesApplied + 1
            End If
        End If

NextRow:
    Next key

    Profiler_RecordOperation "GanttStyleOnlyRecordsApplied", stylesApplied, 0#
    GanttRenderer_ApplyAnalyticsStyleOnlyRecords = (stylesApplied = stylesExpected)

End Function '------------------------------------------------------------------------------

' Choisit un marqueur compact pour une tâche d'un jour ou dont la barre serait plus étroite que sa hauteur ; exclut les LOE de cette représentation.
Public Function ShouldDrawCompactTaskMarker( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByVal projectStart As Variant, _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant, _
    ByVal rawDurationDays As Long, _
    ByVal isLoE As Boolean) As Boolean

    Dim perfScope As clsPerfScope

    Dim visualWidth As Double
    Dim minimumReadableWidth As Double

    Set perfScope = Profiler_BeginScope("ShouldDrawCompactTaskMarker", "Shape Decision")

    If isLoE Then Exit Function
    If Not HasValue(startVal) Then Exit Function
    If Not HasValue(finishVal) Then Exit Function

    If rawDurationDays <= 1 Then
        ShouldDrawCompactTaskMarker = True
        Exit Function
    End If

    visualWidth = TimelineWidth(ws, projectStart, startVal, finishVal)
    minimumReadableWidth = GetGanttBarHeight(ws, ganttRow)

    ShouldDrawCompactTaskMarker = (visualWidth > 0 And visualWidth < minimumReadableWidth)

End Function

' Fait décrire la barre et son avancement par le registre puis soumet ces descriptions à la réconciliation commune.
Private Sub DrawTaskBar( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByVal projectStart As Variant, _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant, _
    ByVal progressVal As Double, _
    ByVal isCritical As Boolean, _
    ByVal totalDays As Long, _
    ByVal shapeKey As String, _
    ByVal hasDelta As Boolean, _
    ByVal rawStartVal As Variant, _
    ByVal rawFinishVal As Variant, _
    Optional ByVal isLoE As Boolean = False)

    Dim perfScope As clsPerfScope
    Dim expected As Object

    Set perfScope = Profiler_BeginScope("DrawTaskBar", "Shape Create")
    Set expected = CreateObject("Scripting.Dictionary")

    GanttShapeRegistry_AddTaskBarRecords expected, ws, ganttRow, projectStart, startVal, finishVal, progressVal, isCritical, shapeKey, hasDelta, isLoE
    GanttShapeRegistry_CreateAllFromRecords ws, expected

End Sub

' Confie au registre la description et l'application du losange de jalon, avec ses états de couleur et de simulation.
Private Sub DrawMilestone( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByVal projectStart As Variant, _
    ByVal startVal As Variant, _
    ByVal progressVal As Double, _
    ByVal isCritical As Boolean, _
    ByVal totalDays As Long, _
    ByVal shapeKey As String, _
    ByVal hasDelta As Boolean)

    Dim perfScope As clsPerfScope
    Dim expected As Object

    Set perfScope = Profiler_BeginScope("DrawMilestone", "Shape Create")
    Set expected = CreateObject("Scripting.Dictionary")

    GanttShapeRegistry_AddMilestoneRecord expected, ws, ganttRow, projectStart, startVal, progressVal, isCritical, shapeKey, hasDelta
    GanttShapeRegistry_CreateAllFromRecords ws, expected

End Sub

' Demande au registre la ligne du jour correspondant à l'horizon et aux lignes affichées, puis applique les descriptions produites.
Public Sub DrawTodayLine(ByVal ws As Worksheet, ByVal projectStart As Variant, ByVal totalDays As Long, ByVal rowCount As Long)

    Dim perfScope As clsPerfScope
    Dim expected As Object

    Set perfScope = Profiler_BeginScope("DrawTodayLine", "Shape Create")
    Set expected = CreateObject("Scripting.Dictionary")

    GanttShapeRegistry_AddTodayLineRecord expected, ws, projectStart, totalDays, rowCount
    GanttShapeRegistry_CreateAllFromRecords ws, expected

End Sub

' Traduit le mode d'analyse affiché en clé de colonne du chemin critique ou du chemin le plus long, ou en absence de surbrillance.
Private Function GetGanttAnalyticsPathColumnKey() As String

    EnsureGanttViewInitialized

    Select Case GetGanttAnalyticsPathMode()
        Case GANTT_ANALYTICS_PATH_CP
            GetGanttAnalyticsPathColumnKey = VTS_COL_CRITICAL_PATH
        Case GANTT_ANALYTICS_PATH_LP
            GetGanttAnalyticsPathColumnKey = VTS_COL_LONGEST_PATH
        Case Else
            GetGanttAnalyticsPathColumnKey = vbNullString
    End Select

End Function

' Détermine l'appartenance d'une tâche au chemin sélectionné depuis la projection analytique TEST courante, ou sinon depuis les colonnes WBS.
Public Function ShouldHighlightGanttAnalyticsPath( _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal dataRow As Long, _
    Optional ByVal idVal As String = "", _
    Optional ByVal testById As Object = Nothing, _
    Optional ByVal isTestMode As Boolean = False) As Boolean

    Dim pathColumnKey As String
    Dim pathValue As String

    pathColumnKey = GetGanttAnalyticsPathColumnKey()
    If Len(pathColumnKey) = 0 Then Exit Function

    If isTestMode And GanttLive_IsTestAnalyticsProjectionActive() Then
        pathValue = UCase$(Trim$(GanttLive_GetDisplayAnalyticsPath(idVal, testById, True, pathColumnKey)))
    Else
        If mapWBS Is Nothing Then Exit Function
        If Not mapWBS.exists(pathColumnKey) Then Exit Function
        pathValue = UCase$(Trim$(CStr(dataArr(dataRow, mapWBS(pathColumnKey)))))
    End If

    Select Case pathColumnKey
        Case VTS_COL_CRITICAL_PATH
            ShouldHighlightGanttAnalyticsPath = (pathValue = "CRITICAL")
        Case VTS_COL_LONGEST_PATH
            ShouldHighlightGanttAnalyticsPath = (pathValue = "LONGEST")
    End Select

End Function

' Indique qu'un mode de chemin analytique est sélectionné et qu'une couleur de surbrillance peut donc s'appliquer.
Private Function IsGanttAnalyticsPathHighlightEnabled() As Boolean

    IsGanttAnalyticsPathHighlightEnabled = (Len(GetGanttAnalyticsPathColumnKey()) > 0)

End Function

' Retourne la couleur de chemin analytique uniquement si la surbrillance est active et la tâche concernée ; sinon conserve le bleu normal.
Public Function GetTaskBaseColor(ByVal isCritical As Boolean) As Long

    If IsGanttAnalyticsPathHighlightEnabled() And isCritical Then
        GetTaskBaseColor = COLOR_TASK_CRITICAL
    Else
        GetTaskBaseColor = COLOR_TASK_BLUE
    End If

End Function

' Donne la priorité au vert d'achèvement d'une synthèse, puis à la surbrillance analytique, avant la couleur normale.
Private Function GetSummaryLineColor( _
    ByVal isCritical As Boolean, _
    ByVal isComplete As Boolean) As Long

    If isComplete Then
        GetSummaryLineColor = COLOR_PROGRESS_GREEN
    ElseIf IsGanttAnalyticsPathHighlightEnabled() And isCritical Then
        GetSummaryLineColor = COLOR_TASK_CRITICAL
    Else
        GetSummaryLineColor = COLOR_TASK_BLUE
    End If

End Function

' Recherche une WBS descendante dans les données pour savoir si la WBS fournie représente une synthèse.
Private Function IsParentWBS(ByVal wbs As String, ByRef dataArr As Variant, ByVal mapWBS As Object) As Boolean

    Dim i As Long
    Dim otherWBS As String
    Dim prefix As String

    If Trim$(wbs) = "" Then Exit Function

    prefix = wbs & "."

    For i = 1 To UBound(dataArr, 1)
        otherWBS = NormalizeWBS(CStr(dataArr(i, mapWBS(VTS_COL_WBS))))
        If left$(otherWBS, Len(prefix)) = prefix Then
            IsParentWBS = True
            Exit Function
        End If
    Next i

End Function

' Estime la date couverte par l'avancement calendaire pour colorer la progression en vert ou orange. Tolère un jour de retard pour la considérer à jour et renvoie aussi la date couverte.
Public Function GetProgressFillColor( _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant, _
    ByVal progressVal As Double, _
    Optional ByRef coveredThrough As Variant) As Variant

    Dim durationVal As Double
    Dim coveredDays As Long
    Dim progressFinish As Double
    Dim todayVal As Double

    coveredThrough = Empty
    If progressVal <= 0 Then Exit Function

    If progressVal >= 1 Then
        If HasValue(finishVal) Then coveredThrough = finishVal
        GetProgressFillColor = COLOR_PROGRESS_GREEN
        Exit Function
    End If

    If Not HasValue(startVal) Then Exit Function
    If Not HasValue(finishVal) Then Exit Function

    durationVal = CDbl(finishVal) - CDbl(startVal) + 1
    If durationVal <= 0 Then Exit Function

    coveredDays = Int(durationVal * progressVal + 0.999999)
    If coveredDays < 1 Then coveredDays = 1

    progressFinish = CDbl(startVal) + coveredDays - 1
    coveredThrough = progressFinish
    todayVal = CDbl(Date)

    ' Tolérance : on considère "à jour" si le progress couvre aujourd'hui - 1
    If progressFinish >= todayVal - 1 Then
        GetProgressFillColor = COLOR_PROGRESS_GREEN
    Else
        GetProgressFillColor = COLOR_PROGRESS_ORANGE
    End If

End Function

' Prépare pour toutes les synthèses l'indicateur disant si chacune de leurs tâches feuilles est achevée.
Public Function GanttHierarchy_BuildLeafCompletionByAncestor(ByRef dataArr As Variant, ByVal mapWBS As Object) As Object

    Set GanttHierarchy_BuildLeafCompletionByAncestor = _
        GanttHierarchy_BuildLeafCompletionByAncestorForRows(dataArr, mapWBS, Empty)

End Function


' Parcourt les feuilles et remonte leur achèvement aux ancêtres, en ne conservant que les synthèses ciblées si des lignes sont fournies. La reconnaissance d'une feuille suppose les WBS regroupées dans leur ordre hiérarchique.
Public Function GanttHierarchy_BuildLeafCompletionByAncestorForRows( _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object, _
    ByVal affectedRows As Variant) As Object

    Dim perfScope As clsPerfScope
    Dim parentMap As Object
    Dim targetParents As Object
    Dim rowCount As Long
    Dim i As Long
    Dim wbsVal As String
    Dim nextWbs As String
    Dim parentWbs As String
    Dim progressVal As Double
    Dim isLeaf As Boolean
    Dim useTargets As Boolean
    Dim rowKeys As Variant
    Dim key As Variant

    Set perfScope = Profiler_BeginScope("GanttHierarchy_BuildLeafCompletionByAncestor", "Gantt Projection")
    Set parentMap = CreateObject("Scripting.Dictionary")
    Set targetParents = CreateObject("Scripting.Dictionary")
    rowCount = UBound(dataArr, 1)
    useTargets = IsObject(affectedRows)

    If useTargets Then
        rowKeys = affectedRows.keys
        For Each key In rowKeys
            i = CLng(key)
            If i >= 1 And i <= rowCount Then
                wbsVal = NormalizeWBS(CStr(dataArr(i, mapWBS(VTS_COL_WBS))))
                If wbsVal <> "" Then
                    targetParents(wbsVal) = True
                End If
            End If
        Next key
        Profiler_RecordOperation "GanttHierarchyTargetParents", targetParents.count, 0#
    End If

    For i = 1 To rowCount
        wbsVal = NormalizeWBS(CStr(dataArr(i, mapWBS(VTS_COL_WBS))))
        If wbsVal = "" Then GoTo NextI

        nextWbs = vbNullString
        If i < rowCount Then nextWbs = NormalizeWBS(CStr(dataArr(i + 1, mapWBS(VTS_COL_WBS))))
        isLeaf = Not (nextWbs <> "" And left$(nextWbs, Len(wbsVal) + 1) = wbsVal & ".")
        If Not isLeaf Then GoTo NextI

        If HasValue(dataArr(i, mapWBS(VTS_COL_PROGRESS_PERCENT))) Then
            progressVal = CDbl(dataArr(i, mapWBS(VTS_COL_PROGRESS_PERCENT)))
        Else
            progressVal = 0
        End If

        parentWbs = GetParentWBS(wbsVal)
        Do While parentWbs <> ""
            If Not useTargets Or targetParents.exists(parentWbs) Then
                If Not parentMap.exists(parentWbs) Then parentMap(parentWbs) = True
                If progressVal < 1 Then parentMap(parentWbs) = False
            End If
            parentWbs = GetParentWBS(parentWbs)
        Loop

NextI:
    Next i

    Profiler_RecordOperation "GanttHierarchyLeafCompletionRows", rowCount, 0#
    Set GanttHierarchy_BuildLeafCompletionByAncestorForRows = parentMap

End Function '------------------------------------------------------------------------------

' Lit l'état d'achèvement d'une synthèse dans la carte préparée et reste faux si elle n'est pas connue.
Private Function ParentIsCompleteFromMap(ByVal parentWbs As String, ByVal parentCompleteMap As Object) As Boolean

    If parentCompleteMap Is Nothing Then Exit Function
    If parentWbs = "" Then Exit Function

    If parentCompleteMap.exists(parentWbs) Then
        ParentIsCompleteFromMap = CBool(parentCompleteMap(parentWbs))
    End If

End Function

' Dessine via le registre un marqueur compact centré sur les dates réelles de la tâche, même si son nom historique évoque une semaine unique.
Private Sub DrawSingleWeekTask( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByVal projectStart As Variant, _
    ByVal startVal As Variant, _
    ByVal progressVal As Double, _
    ByVal isCritical As Boolean, _
    ByVal totalDays As Long, _
    ByVal shapeKey As String, _
    ByVal hasDelta As Boolean, _
    Optional ByVal finishVal As Variant)

    Dim perfScope As clsPerfScope
    Dim expected As Object
    Dim markerFinishVal As Variant

    Set perfScope = Profiler_BeginScope("DrawSingleWeekTask", "Shape Create")
    Set expected = CreateObject("Scripting.Dictionary")

    markerFinishVal = finishVal
    If Not HasValue(markerFinishVal) Then markerFinishVal = startVal

    GanttShapeRegistry_AddCompactTaskRecords expected, ws, ganttRow, projectStart, startVal, markerFinishVal, progressVal, isCritical, shapeKey, hasDelta
    GanttShapeRegistry_CreateAllFromRecords ws, expected

End Sub

' Transforme la fraction d'avancement en intervalle de dates couvertes, puis l'étend aux limites de périodes lorsque l'échelle est agrégée.
Private Sub GetRenderProgressBounds( _
    ByVal rawStartVal As Variant, _
    ByVal rawFinishVal As Variant, _
    ByVal progressVal As Double, _
    ByRef renderStartOut As Variant, _
    ByRef renderFinishOut As Variant)

    Dim rawDuration As Long
    Dim coveredDays As Long
    Dim rawProgressFinish As Date

    renderStartOut = Empty
    renderFinishOut = Empty

    If progressVal <= 0 Then Exit Sub
    If Not HasValue(rawStartVal) Then Exit Sub
    If Not HasValue(rawFinishVal) Then Exit Sub

    rawDuration = CLng(CDbl(rawFinishVal) - CDbl(rawStartVal) + 1)
    If rawDuration <= 0 Then Exit Sub

    coveredDays = Int(rawDuration * WorksheetFunction.Min(progressVal, 1) + 0.999999)
    If coveredDays < 1 Then coveredDays = 1

    rawProgressFinish = CDate(rawStartVal) + coveredDays - 1

    If IsAggregatedScaleMode() Then
        renderStartOut = GetScalePeriodStart(CDate(rawStartVal))
        renderFinishOut = GetScalePeriodFinish(rawProgressFinish)
    Else
        renderStartOut = rawStartVal
        renderFinishOut = rawProgressFinish
    End If

End Sub

' Indexe les WBS qui sont parents directs d'au moins une ligne pour reconnaître les synthèses sans rescanner les données à chaque dessin.
Public Function GanttHierarchy_BuildDirectParentPresenceFromWbs( _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object) As Object

    Dim perfScope As clsPerfScope

    Dim d As Object
    Dim r As Long
    Dim wbsVal As String
    Dim parentWbs As String

    Set perfScope = Profiler_BeginScope("GanttHierarchy_BuildDirectParentPresenceFromWbs", "Dictionary")

    Set d = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(dataArr, 1)
        wbsVal = NormalizeWBS(CStr(dataArr(r, mapWBS(VTS_COL_WBS))))
        parentWbs = GetParentWBS(wbsVal)

        If parentWbs <> "" Then
            d(parentWbs) = True
        End If
    Next r

    Set GanttHierarchy_BuildDirectParentPresenceFromWbs = d

End Function

' Associe chaque ID de tâche à sa ligne physique Gantt en suivant l'ordre des données WBS projetées.
Public Function GanttRenderer_BuildWbsRowById( _
    ByRef dataArr As Variant, _
    ByVal mapWBS As Object) As Object

    Dim perfScope As clsPerfScope

    Dim d As Object
    Dim r As Long
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("GanttRenderer_BuildWbsRowById", "Dictionary")

    Set d = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(dataArr, 1)
        idVal = Trim$(CStr(dataArr(r, mapWBS(VTS_COL_ID))))
        If idVal <> "" Then
            d(idVal) = FIRST_TASK_ROW + r - 1
        End If
    Next r

    Set GanttRenderer_BuildWbsRowById = d

End Function

' Ancre les trois traits de synthèse sur les dates et les soumet au registre, avec priorité au contour de différence simulée. Hors session de style seul, crée ou ajuste directement son libellé tronqué à droite.
Private Sub DrawSummaryBar( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByVal projectStart As Variant, _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant, _
    ByVal isCritical As Boolean, _
    ByVal totalDays As Long, _
    ByVal shapeKey As String, _
    ByVal labelText As String, _
    ByVal hasDelta As Boolean, _
    ByVal isComplete As Boolean)

    Dim perfScope As clsPerfScope

    Dim x1 As Double
    Dim x2 As Double
    Dim yTop As Double
    Dim yMid As Double
    Dim yBottom As Double
    Dim displayText As String
    Dim maxLen As Long
    Dim txtShape As shape
    Dim textLeft As Double
    Dim textTop As Double
    Dim lineColor As Long

    Set perfScope = Profiler_BeginScope("DrawSummaryBar", "Shape Create")

    If Not HasValue(startVal) Then Exit Sub
    If Not HasValue(finishVal) Then Exit Sub

    'Strict date-column anchoring.
    x1 = TimelineLeft(ws, projectStart, startVal)
    x2 = TimelineRightAfterFinish(ws, projectStart, finishVal)

    If x2 <= x1 Then Exit Sub

    yTop = GetGanttSummaryTop(ws, ganttRow)
    yMid = GetGanttRowMid(ws, ganttRow)
    yBottom = GetGanttSummaryBottom(ws, ganttRow)

    lineColor = GetSummaryLineColor(isCritical, isComplete)

    If hasDelta Then lineColor = RGB(255, 192, 0)

    GanttRenderer_UpsertSummaryLine ws, shapeKey & "_H", x1, yMid, x2, yMid, lineColor
    GanttRenderer_UpsertSummaryLine ws, shapeKey & "_L", x1, yTop, x1, yBottom, lineColor
    GanttRenderer_UpsertSummaryLine ws, shapeKey & "_R", x2, yTop, x2, yBottom, lineColor

    If GanttShapeRegistry_IsStyleOnlySession() Then Exit Sub

    maxLen = 28

    displayText = Trim$(labelText)
    If Len(displayText) > maxLen Then
        displayText = left$(displayText, maxLen) & "..."
    End If

    textLeft = x2 + 8
    textTop = GetGanttRowTop(ws, ganttRow)

    GanttShapeRegistry_RegisterExpectedName shapeKey & "_TXT"

    On Error Resume Next
    Set txtShape = ws.Shapes(shapeKey & "_TXT")
    On Error GoTo 0

    If txtShape Is Nothing Then
        Set txtShape = ws.Shapes.AddTextbox( _
            msoTextOrientationHorizontal, textLeft, textTop, 220, GetGanttRowHeight(ws, ganttRow))
        txtShape.name = shapeKey & "_TXT"
        ApplyGanttRenderShapePlacement txtShape
        Profiler_RecordOperation "GanttDiffShapesCreated", 1, 0#
    Else
        Profiler_RecordOperation "GanttDiffShapesInspected", 1, 0#
    End If

    If Abs(txtShape.left - textLeft) > 0.1 Or _
       Abs(txtShape.top - textTop) > 0.1 Or _
       Abs(txtShape.width - 220) > 0.1 Or _
       Abs(txtShape.height - GetGanttRowHeight(ws, ganttRow)) > 0.1 Then
        txtShape.left = textLeft
        txtShape.top = textTop
        txtShape.width = 220
        txtShape.height = GetGanttRowHeight(ws, ganttRow)
        Profiler_RecordOperation "GanttDiffGeometriesUpdated", 1, 0#
    End If

    With txtShape
        If .Line.Visible <> msoFalse Then .Line.Visible = msoFalse
        If .fill.Visible <> msoFalse Then .fill.Visible = msoFalse
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
    End With

    With txtShape.TextFrame2.TextRange
        If .text <> displayText Then .text = displayText
        .font.size = 10.5
        .font.fill.ForeColor.RGB = RGB(80, 80, 80)
    End With

End Sub

' Décrit un segment de synthèse avec ses extrémités, sa couleur et son épaisseur puis le remet au registre commun.
Private Sub GanttRenderer_UpsertSummaryLine( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal x1 As Double, _
    ByVal y1 As Double, _
    ByVal x2 As Double, _
    ByVal y2 As Double, _
    ByVal lineColor As Long)

    Dim rec As Object

    Set rec = CreateObject("Scripting.Dictionary")
    rec("Name") = shapeName
    rec("Family") = "SUM"
    rec("Subtype") = "LINE"
    rec("IsLine") = True
    rec("X1") = x1
    rec("Y1") = y1
    rec("X2") = x2
    rec("Y2") = y2
    rec("Left") = WorksheetFunction.Min(x1, x2)
    rec("Top") = WorksheetFunction.Min(y1, y2)
    rec("Width") = Abs(x2 - x1)
    rec("Height") = Abs(y2 - y1)
    rec("Visible") = True
    rec("LineColor") = lineColor
    rec("LineWeight") = 2.25
    rec("DashStyle") = msoLineSolid
    rec("ZFront") = False

    GanttShapeRegistry_RegisterExpectedName shapeName
    GanttShapeRegistry_UpsertShapeFromRecord ws, rec

End Sub

' Calcule l'avancement calendaire automatique d'une LOE entre ses deux dates, borné entre zéro et un, sans utiliser de saisie manuelle de pourcentage.
Public Function GetLoEProgressFromToday( _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant) As Double

    Dim durationVal As Double
    Dim rawProgress As Double

    GetLoEProgressFromToday = 0#

    If Not HasValue(startVal) Then Exit Function
    If Not HasValue(finishVal) Then Exit Function

    durationVal = CDbl(finishVal) - CDbl(startVal) + 1
    If durationVal <= 0 Then Exit Function

    rawProgress = (CDbl(Date) - CDbl(startVal) + 1) / durationVal

    If rawProgress < 0 Then
        GetLoEProgressFromToday = 0#
    ElseIf rawProgress > 1 Then
        GetLoEProgressFromToday = 1#
    Else
        GetLoEProgressFromToday = rawProgress
    End If

End Function




