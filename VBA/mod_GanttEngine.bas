Attribute VB_Name = "mod_GanttEngine"
Option Explicit

' Nom et mission : mod_GanttEngine est le point commun de validation des mises à jour physiques du Gantt.
' Responsabilité : choisit le traitement sans changement, incrémental ou complet, appelle le rendu partagé et sa finalisation, ou marque un rendu différé.
' Entrées : source déclarée, portée demandée, intention d'affichage et raison ; l'état GanttLive fournit séparément le mode normal, Test ou scénario effectif.
' Sorties : succès du commit, état prêt validé pour un rendu immédiat, ou marquage d'une actualisation différée, avec compteurs de décision.
' Interactions : RunGanttRefreshCore réalise le rendu ; Gantt_FinalizeReadyState valide sa cohérence ; les états froid et différé suivent les travaux en attente ; GanttDrag est réarmé pour une vue montrée.
' Limites : ne calcule pas les dates métier et ne sélectionne pas la projection à partir du seul paramètre dataSource. Le mode différé n'atteste pas READY ; une reprise complète n'est tentée qu'après échec ou escalade du traitement demandé.


'===============================================================================
' DOMAIN : Gantt
'
' Owns the single product path that turns the current planning projection into a
' READY Gantt. User workflows choose only a data source and a scope; they do not
' own rendering, SVG commit, or READY.
'===============================================================================

Public Const GANTT_DATA_SOURCE_NORMAL As String = "NORMAL"
Public Const GANTT_DATA_SOURCE_TEST As String = "TEST"
Public Const GANTT_DATA_SOURCE_SCENARIO As String = "SCENARIO"

Public Const GANTT_UPDATE_SCOPE_NOOP As String = "NOOP"
Public Const GANTT_UPDATE_SCOPE_PARTIAL As String = "PARTIAL"
Public Const GANTT_UPDATE_SCOPE_INCREMENTAL As String = "INCREMENTAL"
Public Const GANTT_UPDATE_SCOPE_FULL As String = "FULL"
Public Const GANTT_UPDATE_SCOPE_DEFER As String = "DEFER"

Public Const GANTT_RENDER_INTENT_OFFSCREEN As String = "OFFSCREEN"
Public Const GANTT_RENDER_INTENT_SHOW As String = "SHOW"
Public Const GANTT_RENDER_INTENT_DEFER As String = "DEFER"


' Fait converger la mise à jour vers le rendu commun puis sa validation READY, avec escalade vers un traitement complet si nécessaire. Une intention différée marque seulement le rendu en attente et conserve la dernière vue physique engagée.
Public Function CommitGanttUpdate( _
    ByVal dataSource As String, _
    ByVal updateScope As String, _
    ByVal renderIntent As String, _
    Optional ByVal reason As String = "") As Boolean

    Dim perfScope As clsPerfScope
    Dim ws As Worksheet
    Dim normalizedSource As String
    Dim normalizedScope As String
    Dim normalizedIntent As String
    Dim requestedScope As String
    Dim escalationReason As String
    Dim coreEffectiveScope As String
    Dim finalizeReason As String
    Dim scopeAlreadyRendered As Boolean
    Dim ready As Boolean

    Set perfScope = Profiler_BeginScope("CommitGanttUpdate", "Gantt Engine")
    On Error GoTo Failed

    normalizedSource = UCase$(Trim$(dataSource))
    normalizedScope = UCase$(Trim$(updateScope))
    normalizedIntent = UCase$(Trim$(renderIntent))
    requestedScope = normalizedScope
    If normalizedScope = GANTT_UPDATE_SCOPE_PARTIAL Then normalizedScope = GANTT_UPDATE_SCOPE_INCREMENTAL

    Set ws = ThisWorkbook.Worksheets("GANTT")
    GanttEngine_PrepareShowIntent ws, normalizedIntent, reason

    Select Case normalizedIntent
        Case GANTT_RENDER_INTENT_DEFER
            ' Pending planning is not a mutation of the last committed physical view.
            ' Reuse is decided by the common renderer, never by the DEFER adapter.
            GanttRefresh_MarkRenderSignatureDirty "DeferredPlanning"
            GanttDeferredRender_MarkPending "CommitGanttUpdate|DEFER|" & reason
            Profiler_RecordOperation "GanttEngineDeferredCommits", 1, 0#
            CommitGanttUpdate = True
            Exit Function
    End Select

    Select Case normalizedScope
        Case GANTT_UPDATE_SCOPE_NOOP
            ready = Gantt_IsReadyStateValid()
            If Not ready Then
                normalizedScope = GANTT_UPDATE_SCOPE_INCREMENTAL
                escalationReason = "NoopReadyValidationFailed"
            End If

        Case GANTT_UPDATE_SCOPE_INCREMENTAL
            GanttColdState_MarkPending "CommitGanttUpdate|INCREMENTAL|" & normalizedSource & "|" & reason
            RunGanttRefreshCore True, False, False
            coreEffectiveScope = UCase$(Trim$(GanttRefresh_LastEffectiveScope()))
            If coreEffectiveScope = GANTT_UPDATE_SCOPE_FULL Then
                normalizedScope = GANTT_UPDATE_SCOPE_FULL
                escalationReason = "CoreFullScope"
                GanttColdState_MarkPending "CommitGanttUpdate|FULL|" & normalizedSource & "|" & reason
                finalizeReason = "CommitGanttUpdate|FULL|" & normalizedSource & "|" & reason
            Else
                finalizeReason = "CommitGanttUpdate|INCREMENTAL|" & normalizedSource & "|" & reason
            End If
            ready = GanttRefresh_LastRunSucceeded() And _
                Gantt_FinalizeReadyState(finalizeReason)
            If ready Then scopeAlreadyRendered = True
            If Not ready And normalizedScope <> GANTT_UPDATE_SCOPE_FULL Then
                Profiler_RecordOperation "GanttEngineIncrementalFallbacks", 1, 0#
                normalizedScope = GANTT_UPDATE_SCOPE_FULL
                escalationReason = "IncrementalReadyValidationFailed"
            End If

        Case GANTT_UPDATE_SCOPE_FULL
            ' handled below

        Case Else
        Err.Raise 5, "CommitGanttUpdate", PlanningMessageText_Format("GANTT.ERROR.UNKNOWN_UPDATE_SCOPE", _
            TextCatalog_Arguments("Scope", updateScope), TextCatalog_Arguments("Scope", updateScope))
    End Select

    If normalizedScope = GANTT_UPDATE_SCOPE_FULL And Not scopeAlreadyRendered Then
        GanttColdState_MarkPending "CommitGanttUpdate|FULL|" & normalizedSource & "|" & reason
        RunGanttRefreshCore False, False, False
        coreEffectiveScope = UCase$(Trim$(GanttRefresh_LastEffectiveScope()))
        If Len(coreEffectiveScope) > 0 Then normalizedScope = coreEffectiveScope
        ready = GanttRefresh_LastRunSucceeded() And _
            Gantt_FinalizeReadyState("CommitGanttUpdate|FULL|" & normalizedSource & "|" & reason)
    End If

    If Not ready Then GoTo Failed

    GanttDeferredRender_Clear "Committed|" & reason
    If normalizedIntent = GANTT_RENDER_INTENT_SHOW Then ws.Activate

    GanttEngine_RearmDragWatcherIfReady normalizedIntent
    GanttEngine_RecordScopeDecision requestedScope, normalizedScope, escalationReason
    Profiler_RecordOperation "GanttEngineCommits_" & normalizedScope, 1, 0#
    CommitGanttUpdate = True
    Exit Function

Failed:
    If normalizedScope <> GANTT_UPDATE_SCOPE_FULL And normalizedIntent <> GANTT_RENDER_INTENT_DEFER Then
        On Error Resume Next
        Err.Clear
        escalationReason = "EngineErrorFallback"
        GanttColdState_MarkPending "CommitGanttUpdateErrorFallback|FULL|" & normalizedSource & "|" & reason
        RunGanttRefreshCore False, False, False
        coreEffectiveScope = UCase$(Trim$(GanttRefresh_LastEffectiveScope()))
        ready = GanttRefresh_LastRunSucceeded() And _
            Gantt_FinalizeReadyState("CommitGanttUpdate|ERROR_FALLBACK_FULL|" & normalizedSource & "|" & reason)
        If ready Then
            GanttDeferredRender_Clear "CommittedErrorFallback|" & reason
            If normalizedIntent = GANTT_RENDER_INTENT_SHOW Then ws.Activate
            GanttEngine_RearmDragWatcherIfReady normalizedIntent
            GanttEngine_RecordScopeDecision requestedScope, GANTT_UPDATE_SCOPE_FULL, escalationReason
            Profiler_RecordOperation "GanttEngineErrorFallbackFull", 1, 0#
            CommitGanttUpdate = True
            Exit Function
        End If
        On Error GoTo 0
    End If

    GanttColdState_MarkPending "CommitGanttUpdateFailed|" & reason
    CommitGanttUpdate = False

End Function


' Enregistre dans le profileur la portée demandée, celle réellement utilisée et la raison d'une éventuelle escalade.
Private Sub GanttEngine_RecordScopeDecision( _
    ByVal requestedScope As String, _
    ByVal effectiveScope As String, _
    ByVal escalationReason As String)

    If Len(requestedScope) > 0 Then
        Profiler_RecordOperation "GanttEngineRequestedScope_" & requestedScope, 1, 0#
    End If
    If Len(effectiveScope) > 0 Then
        Profiler_RecordOperation "GanttEngineEffectiveScope_" & effectiveScope, 1, 0#
    End If
    If Len(escalationReason) > 0 Then
        Profiler_RecordOperation "GanttEngineEscalationReason_" & escalationReason, 1, 0#
    End If

End Sub


' Consulte la conformité de l'état physique des dépendances SVG ; considère cet état comme à reprendre si le contrôle échoue.
Public Function GanttEngine_IsPhysicalGeometryDirty() As Boolean

    Dim ws As Worksheet

    On Error GoTo Dirty
    Set ws = ThisWorkbook.Worksheets("GANTT")
    GanttEngine_IsPhysicalGeometryDirty = Not GanttDependencySvg_IsPhysicalStateCurrent(ws)
    Exit Function

Dirty:
    GanttEngine_IsPhysicalGeometryDirty = True

End Function


' Réarme la surveillance des déplacements après une mise à jour réussie destinée à être montrée, sans le faire pour un rendu hors écran.
Private Sub GanttEngine_RearmDragWatcherIfReady(ByVal renderIntent As String)

    On Error Resume Next
    If UCase$(Trim$(renderIntent)) = GANTT_RENDER_INTENT_SHOW Then
        GanttDrag_EnsureArmed
    End If
    On Error GoTo 0

End Sub


' Prépare la disposition visuelle avant dessin si le Gantt doit être montré et n'est pas déjà la feuille active.
Private Sub GanttEngine_PrepareShowIntent( _
    ByVal ws As Worksheet, _
    ByVal renderIntent As String, _
    ByVal reason As String)

    If ws Is Nothing Then Exit Sub
    If UCase$(Trim$(renderIntent)) <> GANTT_RENDER_INTENT_SHOW Then Exit Sub

    If Not ActiveSheet Is Nothing Then
        If ActiveSheet Is ws Then
            Profiler_RecordOperation "GanttEngineShowIntentAlreadyActive", 1, 0#
            Exit Sub
        End If
    End If

    EnsureGanttVisualLayoutReadyBeforeDrawing ws, True, True
    Profiler_RecordOperation "GanttEngineShowIntentActivations", 1, 0#

End Sub


' Déduit la source active du mode de rendu en attente, puis du mode de simulation courant, avec NORMAL par défaut.
Public Function GanttEngine_ActiveDataSource() As String

    Dim modeValue As String

    modeValue = UCase$(Trim$(GanttLive_GetPendingRenderMode()))
    If modeValue = "" Then modeValue = UCase$(Trim$(GanttLive_GetActiveSimulationMode()))

    Select Case modeValue
        Case GANTT_DATA_SOURCE_TEST
            GanttEngine_ActiveDataSource = GANTT_DATA_SOURCE_TEST
        Case GANTT_DATA_SOURCE_SCENARIO
            GanttEngine_ActiveDataSource = GANTT_DATA_SOURCE_SCENARIO
        Case Else
            GanttEngine_ActiveDataSource = GANTT_DATA_SOURCE_NORMAL
    End Select

End Function
