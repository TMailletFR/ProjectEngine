Attribute VB_Name = "mod_GanttViewState"
Option Explicit

' Nom et mission : mod_GanttViewState conserve les choix d'affichage du Gantt et traite leurs commandes de bascule.
' Responsabilité : il possède l'état de vue détaillée ou synthétique, d'échelle, de contraintes et de chemin analytique, ainsi que la visibilité des lignes et formes associées.
' Entrées : positions des contrôles existants, indicateurs S de la WBS, état physique du Gantt et commandes utilisateur.
' Sorties : état d'affichage en mémoire, lignes masquées ou visibles, contrôles synchronisés et demandes de mise à jour transmises au moteur commun.
' Interactions : GanttUiControls affiche les commandes, le moteur de commit applique les changements de géométrie et le service de déplacement suspend ou reprend sa surveillance.
' Limites : il ne recalcule pas le planning et ne possède pas de moteur de dessin distinct ; changer l'échelle demande actuellement un rendu complet par le commit commun.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Possede l'etat runtime du domaine et ses transitions explicites.
' Ne persiste ni ne recalcule les donnees metier sauf mention contraire.
'
' EN
' Owns domain runtime state and its explicit transitions.
' Does not persist or recalculate business data unless stated otherwise.
'
' CONTRATS / CONTRACTS : SetGanttInternalWrite, GetGanttInternalWrite, SetGanttPreserveTestInputs, GetGanttPreserveTestInputs, EnsureGanttViewInitialized, GetGanttViewMode, GetGanttShowCriticalPath, GetGanttTimelineScaleMode
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' GANTT display state, toggle callbacks and view filtering.
' Shape.OnAction macro names are intentionally preserved.
'=====================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const WBS_SHEET As String = "WBS"
Private Const WBS_TABLE As String = "tbl_WBS"
Private Const FIRST_TIMELINE_COL As Long = 11
Private Const HEADER_ROW_2 As Long = 4
Private Const FIRST_TASK_ROW As Long = 5
Private Const COL_LOGIC As Long = 10
Private Const GANTT_ROW_HEIGHT_TASK As Double = 18
Private Const BTN_VIEW_BG_NAME As String = "btn_Gantt_View_BG"
Private Const BTN_VIEW_KNOB_NAME As String = "btn_Gantt_View_Knob"
Private Const BTN_SCALE_BG_NAME As String = "btn_Gantt_Scale_BG"
Private Const BTN_SCALE_KNOB_NAME As String = "btn_Gantt_Scale_Knob"
Private Const BTN_CONSTRAINT_BG_NAME As String = "btn_Gantt_Constraint_BG"
Private Const BTN_CONSTRAINT_KNOB_NAME As String = "btn_Gantt_Constraint_Knob"
Private Const BTN_CP_BG_NAME As String = "btn_Gantt_CP_BG"
Private Const BTN_CP_KNOB_NAME As String = "btn_Gantt_CP_Knob"
Private Const BTN_CP_MULTI_BG_NAME As String = "shp_GANTT_CPMode_BG"
Private Const BTN_CP_MULTI_KNOB_NAME As String = "shp_GANTT_CPMode_Knob"
Private Const GANTT_SCALE_DAY As String = "DAY"
Private Const GANTT_SCALE_WEEK As String = "WEEK"
Private Const GANTT_SCALE_MONTH As String = "MONTH"
Private Const GANTT_VIEW_DETAIL As String = "DETAIL"
Private Const GANTT_VIEW_SUMMARY As String = "SUMMARY"
Private Const GANTT_ANALYTICS_PATH_NONE As String = "NONE"
Private Const GANTT_ANALYTICS_PATH_CP As String = "CP"
Private Const GANTT_ANALYTICS_PATH_LP As String = "LP"

Private gGanttViewMode As String
Private gPreserveTestInputs As Boolean
Private gGanttInternalWrite As Boolean
Private gAnalyticsPathMode As String
Private gShowConstraints As Boolean
Private gShowConstraintsInitialized As Boolean
Private gTimelineScaleMode As String
Private gGanttUiStateBootstrapped As Boolean

' Indique aux événements qu'une écriture Gantt provient de l'application plutôt que d'une saisie utilisateur.
Public Sub SetGanttInternalWrite(ByVal internalWrite As Boolean)
    gGanttInternalWrite = internalWrite
End Sub

' Expose l'indicateur d'écriture interne pour que les gestionnaires d'événements adaptent leur traitement.
Public Function GetGanttInternalWrite() As Boolean
    GetGanttInternalWrite = gGanttInternalWrite
End Function

' Fixe si les prochaines opérations de rendu doivent conserver les valeurs de simulation présentes dans le Gantt.
Public Sub SetGanttPreserveTestInputs(ByVal preserveValue As Boolean)
    gPreserveTestInputs = preserveValue
End Sub

' Indique si la conservation des saisies de simulation est demandée pour le rendu en cours.
Public Function GetGanttPreserveTestInputs() As Boolean
    GetGanttPreserveTestInputs = gPreserveTestInputs
End Function

' Récupère une première fois l'état des contrôles de feuille puis complète les choix encore absents avec les valeurs d'affichage initiales.
Public Sub EnsureGanttViewInitialized()

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("EnsureGanttViewInitialized", "Gantt State")

    BootstrapGanttUiStateFromSheet

    If Trim$(gGanttViewMode) = "" Then
        gGanttViewMode = GANTT_VIEW_DETAIL
    End If

    If Trim$(gTimelineScaleMode) = "" Then
        gTimelineScaleMode = GANTT_SCALE_DAY
    End If

    If Trim$(gAnalyticsPathMode) = "" Then
        gAnalyticsPathMode = GANTT_ANALYTICS_PATH_NONE
    End If

    If Not gShowConstraintsInitialized Then
        gShowConstraints = True
        gShowConstraintsInitialized = True
    End If

End Sub

' Déduit les choix d'affichage enregistrés visuellement par la position des curseurs, avec prise en charge des anciens contrôles à deux positions.
Private Sub BootstrapGanttUiStateFromSheet()

    Dim ws As Worksheet
    Dim isOn As Boolean
    Dim pathMode As String

    If gGanttUiStateBootstrapped Then Exit Sub
    gGanttUiStateBootstrapped = True

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    If TryReadGanttTwoStateToggle(ws, BTN_VIEW_BG_NAME, BTN_VIEW_KNOB_NAME, isOn) Then
        If isOn Then
            gGanttViewMode = GANTT_VIEW_SUMMARY
        Else
            gGanttViewMode = GANTT_VIEW_DETAIL
        End If
    End If

    If TryReadGanttScaleToggle(ws, pathMode) Then
        gTimelineScaleMode = pathMode
    ElseIf TryReadGanttTwoStateToggle(ws, BTN_SCALE_BG_NAME, BTN_SCALE_KNOB_NAME, isOn) Then
        If isOn Then
            gTimelineScaleMode = GANTT_SCALE_WEEK
        Else
            gTimelineScaleMode = GANTT_SCALE_DAY
        End If
    End If

    If TryReadGanttTwoStateToggle(ws, BTN_CONSTRAINT_BG_NAME, BTN_CONSTRAINT_KNOB_NAME, isOn) Then
        gShowConstraints = isOn
        gShowConstraintsInitialized = True
    End If

    If TryReadGanttAnalyticsPathToggle(ws, pathMode) Then
        gAnalyticsPathMode = pathMode
    End If

End Sub

' Interprète la position du curseur par rapport au milieu de sa piste et indique si les deux formes nécessaires ont été trouvées.
Private Function TryReadGanttTwoStateToggle( _
    ByVal ws As Worksheet, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByRef isOn As Boolean) As Boolean

    Dim bg As Shape
    Dim knob As Shape

    On Error Resume Next
    Set bg = ws.Shapes(bgName)
    Set knob = ws.Shapes(knobName)
    On Error GoTo 0

    If bg Is Nothing Then Exit Function
    If knob Is Nothing Then Exit Function

    isOn = ((knob.Left + (knob.Width / 2)) >= (bg.Left + (bg.Width / 2)))
    TryReadGanttTwoStateToggle = True

End Function

' Reconnaît les positions aucun chemin, chemin critique ou chemin le plus long, en acceptant aussi l'ancien interrupteur binaire.
Private Function TryReadGanttAnalyticsPathToggle( _
    ByVal ws As Worksheet, _
    ByRef pathMode As String) As Boolean

    Dim bg As Shape
    Dim knob As Shape
    Dim knobCenter As Double
    Dim ratio As Double

    On Error Resume Next
    Set bg = ws.Shapes(BTN_CP_BG_NAME)
    Set knob = ws.Shapes(BTN_CP_KNOB_NAME)
    On Error GoTo 0

    If bg Is Nothing Then Exit Function
    If knob Is Nothing Then Exit Function
    If bg.Width <= 0 Then Exit Function

    knobCenter = knob.Left + (knob.Width / 2)
    ratio = (knobCenter - bg.Left) / bg.Width

    If bg.Width < 40 Then
        If ratio >= 0.5 Then
            pathMode = GANTT_ANALYTICS_PATH_CP
        Else
            pathMode = GANTT_ANALYTICS_PATH_NONE
        End If
    ElseIf ratio >= 0.66 Then
        pathMode = GANTT_ANALYTICS_PATH_LP
    ElseIf ratio >= 0.34 Then
        pathMode = GANTT_ANALYTICS_PATH_CP
    Else
        pathMode = GANTT_ANALYTICS_PATH_NONE
    End If

    TryReadGanttAnalyticsPathToggle = True

End Function

' Lit l'échelle jour, semaine ou mois depuis le curseur et reconnaît l'ancien contrôle limité à jour ou semaine.
Private Function TryReadGanttScaleToggle( _
    ByVal ws As Worksheet, _
    ByRef scaleMode As String) As Boolean

    Dim bg As Shape
    Dim knob As Shape
    Dim knobCenter As Double
    Dim ratio As Double

    On Error Resume Next
    Set bg = ws.Shapes(BTN_SCALE_BG_NAME)
    Set knob = ws.Shapes(BTN_SCALE_KNOB_NAME)
    On Error GoTo 0

    If bg Is Nothing Then Exit Function
    If knob Is Nothing Then Exit Function
    If bg.Width <= 0 Then Exit Function

    knobCenter = knob.Left + (knob.Width / 2)
    ratio = (knobCenter - bg.Left) / bg.Width

    If bg.Width < 40 Then
        If ratio >= 0.5 Then
            scaleMode = GANTT_SCALE_WEEK
        Else
            scaleMode = GANTT_SCALE_DAY
        End If
    ElseIf ratio >= 0.66 Then
        scaleMode = GANTT_SCALE_MONTH
    ElseIf ratio >= 0.34 Then
        scaleMode = GANTT_SCALE_WEEK
    Else
        scaleMode = GANTT_SCALE_DAY
    End If

    TryReadGanttScaleToggle = True

End Function

' Fournit le choix détaillé ou synthétique après initialisation éventuelle depuis la feuille.
Public Function GetGanttViewMode() As String

    If Not gGanttUiStateBootstrapped Or Len(gGanttViewMode) = 0 Then EnsureGanttViewInitialized
    GetGanttViewMode = gGanttViewMode

End Function

' Indique si le mode analytique demandé est précisément le chemin critique, et non le chemin le plus long.
Public Function GetGanttShowCriticalPath() As Boolean
    If Not gGanttUiStateBootstrapped Or Len(gAnalyticsPathMode) = 0 Then EnsureGanttViewInitialized
    GetGanttShowCriticalPath = (gAnalyticsPathMode = GANTT_ANALYTICS_PATH_CP)
End Function

' Choisit le chemin critique ou l'absence de chemin analytique à partir d'une demande booléenne.
Private Sub SetGanttShowCriticalPath(ByVal showValue As Boolean)
    If showValue Then
        gAnalyticsPathMode = GANTT_ANALYTICS_PATH_CP
    Else
        gAnalyticsPathMode = GANTT_ANALYTICS_PATH_NONE
    End If
End Sub

' Fournit l'échelle temporelle courante, en initialisant son état si nécessaire.
Public Function GetGanttTimelineScaleMode() As String

    If Not gGanttUiStateBootstrapped Or Len(gTimelineScaleMode) = 0 Then EnsureGanttViewInitialized
    GetGanttTimelineScaleMode = gTimelineScaleMode

End Function

' Normalise le choix d'échelle et invalide l'index local des dépendances si cette échelle change.
Public Sub SetGanttTimelineScaleMode(ByVal scaleMode As String)

    Dim oldScaleMode As String
    Dim nextScaleMode As String

    EnsureGanttViewInitialized
    oldScaleMode = gTimelineScaleMode

    Select Case UCase$(Trim$(scaleMode))
        Case GANTT_SCALE_MONTH
            nextScaleMode = GANTT_SCALE_MONTH
        Case GANTT_SCALE_WEEK
            nextScaleMode = GANTT_SCALE_WEEK
        Case Else
            nextScaleMode = GANTT_SCALE_DAY
    End Select

    gTimelineScaleMode = nextScaleMode
    If oldScaleMode <> gTimelineScaleMode Then
        GanttDependency_InvalidateLocalIndex "TimelineScaleChanged"
    End If

End Sub

' Fournit le choix de visibilité des contraintes après récupération de l'état initial.
Public Function GetGanttShowConstraints() As Boolean
    If Not gGanttUiStateBootstrapped Or Not gShowConstraintsInitialized Then EnsureGanttViewInitialized
    GetGanttShowConstraints = gShowConstraints
End Function

' Fournit le mode analytique actif parmi aucun, chemin critique et chemin le plus long.
Public Function GetGanttAnalyticsPathMode() As String
    If Not gGanttUiStateBootstrapped Or Len(gAnalyticsPathMode) = 0 Then EnsureGanttViewInitialized
    GetGanttAnalyticsPathMode = gAnalyticsPathMode
End Function

' Bascule détail et synthèse, applique le filtrage des lignes et formes puis réconcilie la surveillance des déplacements autour de l'opération.
Public Sub Toggle_Gantt_View()

    Dim ws As Worksheet
    Dim oldScreenUpdating As Boolean

    EnsureGanttViewInitialized
    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)

    If gGanttViewMode = GANTT_VIEW_SUMMARY Then
        gGanttViewMode = GANTT_VIEW_DETAIL
    Else
        gGanttViewMode = GANTT_VIEW_SUMMARY
    End If

    oldScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo SafeExit

    GanttDrag_PauseForLifecycle
    ApplyCurrentGanttView ws
    GanttUiControls_EnsureCanonical ws

SafeExit:
    On Error Resume Next
    GanttDrag_ReconcileWatchState
    Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0

End Sub

' Fait défiler les trois modes de chemin analytique et demande au flux commun une actualisation des styles seulement.
Public Sub Toggle_Gantt_CriticalPath()

    EnsureGanttViewInitialized
    GanttLocal_PrimeNormalState

    Select Case gAnalyticsPathMode
        Case GANTT_ANALYTICS_PATH_NONE
            gAnalyticsPathMode = GANTT_ANALYTICS_PATH_CP
        Case GANTT_ANALYTICS_PATH_CP
            gAnalyticsPathMode = GANTT_ANALYTICS_PATH_LP
        Case Else
            gAnalyticsPathMode = GANTT_ANALYTICS_PATH_NONE
    End Select

    GanttRefresh_ApplyAnalyticsStyleOnly

End Sub

' Affiche ou efface les repères de contraintes ; si la géométrie des tâches a changé, passe d'abord par le commit incrémental commun.
Public Sub Toggle_Gantt_Constraints()

    Dim ws As Worksheet

    EnsureGanttViewInitialized
    gShowConstraints = Not gShowConstraints
    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)

    If Not GanttDependencySvg_IsTaskGeometryCurrent(ws) Then
        Profiler_RecordOperation "GanttConstraintGeometryInvalidations", 1, 0#
        If Not CommitGanttUpdate( _
            GanttEngine_ActiveDataSource(), _
            GANTT_UPDATE_SCOPE_INCREMENTAL, _
            GANTT_RENDER_INTENT_OFFSCREEN, _
            "Toggle_Gantt_ConstraintsGeometryInvalidation") Then
            Err.Raise 5, "Toggle_Gantt_Constraints", PlanningMessageText_Format("GANTT.ERROR.GEOMETRY_RECONCILIATION")
        End If
        GanttUiControls_RefreshConstraintVisual ws
        Exit Sub
    End If

    GanttUiControls_RefreshConstraintVisual ws
    If gShowConstraints Then
        If Not GanttConstraint_RefreshCurrentOverlay(ws) Then
            Err.Raise 5, "Toggle_Gantt_Constraints", PlanningMessageText_Format("GANTT.ERROR.CONSTRAINT_OVERLAY")
        End If
    Else
        GanttConstraint_ClearCurrentOverlay ws
    End If
    GanttUiControls_RefreshConstraintVisual ws
    GanttDependencySvg_EnsureFrontLayer ws

End Sub

' Fait défiler les échelles jour, semaine et mois puis relance le rendu commun en conservant les saisies de simulation.
Public Sub Toggle_Gantt_Scale()

    Dim nextScaleMode As String

    EnsureGanttViewInitialized

    Select Case gTimelineScaleMode
        Case GANTT_SCALE_DAY
            nextScaleMode = GANTT_SCALE_WEEK
        Case GANTT_SCALE_WEEK
            nextScaleMode = GANTT_SCALE_MONTH
        Case Else
            nextScaleMode = GANTT_SCALE_DAY
    End Select

    SetGanttTimelineScaleMode nextScaleMode

    Refresh_Gantt_AfterScaleChange
    GanttDrag_ReconcileWatchState

End Sub

' Réunit les formes de la feuille par nom pour réutiliser leurs références pendant le filtrage de visibilité.
Private Function BuildGanttShapeIndex(ByVal ws As Worksheet) As Object

    Dim perfScope As clsPerfScope
    Dim shapeIndex As Object
    Dim shp As Shape

    Set perfScope = Profiler_BeginScope("BuildGanttShapeIndex", "Shape Index")
    Set shapeIndex = CreateObject("Scripting.Dictionary")

    If ws Is Nothing Then
        Set BuildGanttShapeIndex = shapeIndex
        Exit Function
    End If

    For Each shp In ws.Shapes
        If Not shapeIndex.Exists(CStr(shp.Name)) Then
            shapeIndex.Add CStr(shp.Name), shp
        End If
    Next shp

    Set BuildGanttShapeIndex = shapeIndex

End Function

' Change la visibilité d'une forme connue seulement si elle diffère déjà de la valeur demandée, et compte les écritures évitées.
Private Sub SetShapeVisibilityIfExists( _
    ByVal shapeIndex As Object, _
    ByVal shapeName As String, _
    ByVal isVisible As Boolean)

    Dim perfScope As clsPerfScope
    Dim shp As Shape

    Set perfScope = Profiler_BeginScope("SetShapeVisibilityIfExists", "Shape Lookup")

    If shapeIndex Is Nothing Then Exit Sub
    If Not shapeIndex.Exists(shapeName) Then Exit Sub

    Set shp = shapeIndex(shapeName)
    If shp.Visible <> IIf(isVisible, msoTrue, msoFalse) Then
        shp.Visible = IIf(isVisible, msoTrue, msoFalse)
        Profiler_RecordCounter "GanttVisibilityWrites", 1
    Else
        Profiler_RecordCounter "GanttVisibilityWritesSkipped", 1
    End If

End Sub

' Applique la visibilité d'une ligne à sa barre, son avancement, son jalon, ses éléments de synthèse et ses repères de contraintes existants.
Private Sub SetRowRenderedShapesVisibility( _
    ByVal ws As Worksheet, _
    ByVal rowNum As Long, _
    ByVal isVisible As Boolean, _
    ByVal shapeIndex As Object)

    Dim perfScope As clsPerfScope

    Dim suffix As String

    Set perfScope = Profiler_BeginScope("SetRowRenderedShapesVisibility", "Shape Visibility")

    If rowNum < FIRST_TASK_ROW Then Exit Sub

    suffix = CStr(rowNum - FIRST_TASK_ROW + 1)

    SetShapeVisibilityIfExists shapeIndex, "TASK_" & suffix, isVisible
    SetShapeVisibilityIfExists shapeIndex, "TASK_" & suffix & "_P", isVisible

    SetShapeVisibilityIfExists shapeIndex, "MS_" & suffix, isVisible

    SetShapeVisibilityIfExists shapeIndex, "SUM_" & suffix & "_H", isVisible
    SetShapeVisibilityIfExists shapeIndex, "SUM_" & suffix & "_L", isVisible
    SetShapeVisibilityIfExists shapeIndex, "SUM_" & suffix & "_R", isVisible
    SetShapeVisibilityIfExists shapeIndex, "SUM_" & suffix & "_TXT", isVisible

    SetConstraintMarkerVisibilityForRow ws, suffix, isVisible, shapeIndex

End Sub

' Ajuste les éléments graphiques des quatre familles de contraintes d'une ligne sans exiger qu'ils soient tous présents.
Private Sub SetConstraintMarkerVisibilityForRow( _
    ByVal ws As Worksheet, _
    ByVal suffix As String, _
    ByVal isVisible As Boolean, _
    ByVal shapeIndex As Object)

    Dim perfScope As clsPerfScope

    Dim tokens As Variant
    Dim token As Variant
    Dim i As Long

    Set perfScope = Profiler_BeginScope("SetConstraintMarkerVisibilityForRow", "Shape Visibility")

    tokens = Array("SNET", "SNLT", "FNET", "FNLT")

    For Each token In tokens
        For i = 1 To 5
            SetShapeVisibilityIfExists shapeIndex, "CSTR_" & suffix & "_" & CStr(token) & "_" & CStr(i), isVisible
        Next i
    Next token

End Sub

' Applique la vue détaillée ou les indicateurs S de la WBS aux lignes et formes ; masque les dépendances dans les vues qui ne les affichent pas et rétablit la hauteur des lignes visibles.
Private Sub ApplyCurrentGanttView( _
    ByVal ws As Worksheet, _
    Optional ByVal freshFullRender As Boolean = False)

    Dim perfScope As clsPerfScope

    Dim lastRow As Long
    Dim r As Long
    Dim showRow As Boolean
    Dim shp As Shape
    Dim oldScreenUpdating As Boolean
    Dim shapeIndex As Object
    Dim summaryFlags As Variant
    Dim summaryColumn As Long
    Dim tblWBS As ListObject

    Set perfScope = Profiler_BeginScope("ApplyCurrentGanttView", "Gantt UI")

    EnsureGanttViewInitialized

    oldScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo SafeExit
    lastRow = GetLastRenderedGanttRow(ws)
    If lastRow < FIRST_TASK_ROW Then GoTo SafeExit

    If GetGanttViewMode() = GANTT_VIEW_DETAIL Then

        For r = FIRST_TASK_ROW To lastRow
            If ws.rows(r).Hidden Then ws.rows(r).Hidden = False
        Next r

        If freshFullRender And Not IsAggregatedScaleMode() Then
            GanttDependencySvg_SetVisible ws, True
            ReconcileGanttViewRowsAfterFiltering ws, lastRow
            Profiler_RecordOperation "GanttFullFreshVisibilityFastPath", 1, 0#
            GoTo SafeExit
        End If

        Set shapeIndex = BuildGanttShapeIndex(ws)
        For r = FIRST_TASK_ROW To lastRow
            SetRowRenderedShapesVisibility ws, r, True, shapeIndex
        Next r

        For Each shp In ws.Shapes
            If Left$(shp.Name, 4) = "DEP_" Then
                If IsAggregatedScaleMode() Then
                    shp.Visible = msoFalse
                Else
                    shp.Visible = msoTrue
                End If
            End If
        Next shp
        GanttDependencySvg_SetVisible ws, Not IsAggregatedScaleMode()

        ReconcileGanttViewRowsAfterFiltering ws, lastRow
        GoTo SafeExit
    End If

    Set tblWBS = ThisWorkbook.Worksheets(WBS_SHEET).ListObjects(WBS_TABLE)
    If tblWBS.DataBodyRange Is Nothing Then GoTo SafeExit
    summaryColumn = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_S).Index
    summaryFlags = tblWBS.ListColumns(summaryColumn).DataBodyRange.Value2
    Set shapeIndex = BuildGanttShapeIndex(ws)
    For r = FIRST_TASK_ROW To lastRow
        If IsArray(summaryFlags) Then
            showRow = (UCase$(Trim$(CStr(summaryFlags(r - FIRST_TASK_ROW + 1, 1)))) = "Y")
        Else
            showRow = (UCase$(Trim$(CStr(summaryFlags))) = "Y")
        End If
        ws.rows(r).Hidden = Not showRow
    Next r

    For r = FIRST_TASK_ROW To lastRow
        SetRowRenderedShapesVisibility ws, r, Not ws.rows(r).Hidden, shapeIndex
    Next r

    For Each shp In ws.Shapes
        If Left$(shp.Name, 4) = "DEP_" Then
            shp.Visible = msoFalse
        End If
    Next shp
    GanttDependencySvg_SetVisible ws, False

    ReconcileGanttViewRowsAfterFiltering ws, lastRow

SafeExit:
    Application.ScreenUpdating = oldScreenUpdating

End Sub

' Déduit la dernière ligne Gantt du nombre de lignes WBS, puis utilise la recherche sur feuille si cette source n'est pas exploitable.
Public Function GetLastRenderedGanttRow(ByVal ws As Worksheet) As Long

    Dim perfScope As clsPerfScope

    Dim tblWBS As ListObject

    Set perfScope = Profiler_BeginScope("GetLastRenderedGanttRow", "Excel Metadata")

    On Error GoTo Fallback

    Set tblWBS = ThisWorkbook.Worksheets(WBS_SHEET).ListObjects(WBS_TABLE)
    If Not tblWBS.DataBodyRange Is Nothing Then
        GetLastRenderedGanttRow = FIRST_TASK_ROW + tblWBS.ListRows.Count - 1
        Exit Function
    End If

Fallback:
    GetLastRenderedGanttRow = GetLastGanttRow(ws)

End Function

' Rétablit la hauteur standard des lignes visibles après filtrage pour conserver une géométrie cohérente.
Private Sub ReconcileGanttViewRowsAfterFiltering(ByVal ws As Worksheet, ByVal lastRow As Long)

    Dim perfScope As clsPerfScope

    Dim r As Long

    Set perfScope = Profiler_BeginScope("ReconcileGanttViewRowsAfterFiltering", "Excel Format")

    If ws Is Nothing Then Exit Sub
    If lastRow < FIRST_TASK_ROW Then Exit Sub


    For r = FIRST_TASK_ROW To lastRow
        If Not ws.rows(r).Hidden Then
            If ws.rows(r).rowHeight <> GANTT_ROW_HEIGHT_TASK Then
                ws.rows(r).rowHeight = GANTT_ROW_HEIGHT_TASK
            End If
        End If
    Next r

End Sub

' Synchronise les contrôles Gantt et applique la visibilité de la vue lorsque l'appelant demande cette remise en état.
Public Sub ApplyGanttUiState( _
    ByVal ws As Worksheet, _
    Optional ByVal rebuildHeaderControls As Boolean = True, _
    Optional ByVal freshFullRender As Boolean = False)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("ApplyGanttUiState", "Gantt UI")

    'The historical flag is retained for source compatibility. Both full and fast
    'paths now share the same differential post-condition for header controls.
    GanttUiControls_EnsureCanonical ws

    If rebuildHeaderControls Then ApplyCurrentGanttView ws, freshFullRender

End Sub


' Compare les indicateurs S aux lignes masquées et aux formes de tâche existantes ; ce contrôle ne vérifie pas à lui seul tout le rendu des dépendances.
Public Function GanttViewState_IsSummaryProjectionCurrent(ByVal ws As Worksheet) As Boolean
    Dim tblWBS As ListObject
    Dim summaryFlags As Variant
    Dim summaryColumn As Long
    Dim shapeIndex As Object
    Dim shapeName As Variant
    Dim suffix As String
    Dim r As Long
    Dim expectedVisible As Boolean

    On Error GoTo Failed
    If ws Is Nothing Then Exit Function
    Set tblWBS = ThisWorkbook.Worksheets(WBS_SHEET).ListObjects(WBS_TABLE)
    If tblWBS.DataBodyRange Is Nothing Then Exit Function
    summaryColumn = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_S).Index
    summaryFlags = tblWBS.ListColumns(summaryColumn).DataBodyRange.Value2
    Set shapeIndex = BuildGanttShapeIndex(ws)
    For r = 1 To tblWBS.ListRows.Count
        If IsArray(summaryFlags) Then
            expectedVisible = (UCase$(Trim$(CStr(summaryFlags(r, 1)))) = "Y")
        Else
            expectedVisible = (UCase$(Trim$(CStr(summaryFlags))) = "Y")
        End If
        If CBool(ws.Rows(FIRST_TASK_ROW + r - 1).Hidden) = expectedVisible Then Exit Function
        suffix = CStr(r)
        For Each shapeName In Array("TASK_" & suffix, "TASK_" & suffix & "_P", _
            "MS_" & suffix, "SUM_" & suffix & "_H", "SUM_" & suffix & "_L", _
            "SUM_" & suffix & "_R", "SUM_" & suffix & "_TXT")
            If shapeIndex.Exists(CStr(shapeName)) Then
                If CBool(shapeIndex(CStr(shapeName)).Visible = msoTrue) <> expectedVisible Then Exit Function
            End If
        Next shapeName
    Next r
    GanttViewState_IsSummaryProjectionCurrent = True
Failed:
End Function

' Demande un commit Gantt complet avec affichage après changement d'échelle et restaure ensuite l'option précédente de conservation des saisies de test.
Private Sub Refresh_Gantt_AfterScaleChange()

    Dim oldPreserve As Boolean

    On Error GoTo SafeExit

    oldPreserve = GetGanttPreserveTestInputs()
    SetGanttPreserveTestInputs True
    CommitGanttUpdate GanttEngine_ActiveDataSource(), GANTT_UPDATE_SCOPE_FULL, GANTT_RENDER_INTENT_SHOW, "Refresh_Gantt_AfterScaleChange"

SafeExit:
    SetGanttPreserveTestInputs oldPreserve

End Sub

' Demande au moteur commun un commit incrémental sans activation de feuille, en préservant temporairement les saisies de simulation.
Private Sub Refresh_Gantt_UI_Only()

    Dim oldPreserve As Boolean

    On Error GoTo SafeExit

    oldPreserve = GetGanttPreserveTestInputs()

    SetGanttPreserveTestInputs True
    CommitGanttUpdate GanttEngine_ActiveDataSource(), GANTT_UPDATE_SCOPE_INCREMENTAL, GANTT_RENDER_INTENT_OFFSCREEN, "Refresh_Gantt_UI_Only"

SafeExit:
    SetGanttPreserveTestInputs oldPreserve

End Sub

