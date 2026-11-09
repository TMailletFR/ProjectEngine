Attribute VB_Name = "mod_GanttSimulationResetService"
Option Explicit

' Nom et mission : mod_GanttSimulationResetService quitte les états temporaires Test ou Scénario pour revenir au planning normal.
' Responsabilité : il coordonne l'effacement des saisies et résultats temporaires, la remise à zéro des modes de simulation et la demande éventuelle de projection normale.
' Entrées : état temporaire des simulations et choix de l'appelant de demander ou non une remise à jour de l'affichage.
' Sorties : états de simulation nettoyés, rendu normal demandé au service commun et diagnostic console si l'opération échoue.
' Interactions : les services de feuille et de stockage effacent leurs données, GanttLive conserve les modes et EnsureGanttForCurrentPlanning rétablit la projection ; la surveillance du déplacement est réconciliée ensuite.
' Limites : il ne possède pas de moteur de rendu séparé et ne recalcule pas lui-même le planning ; False permet à un orchestrateur de reprendre exactement ce nettoyage sans lui déléguer son affichage.


' Nettoie les saisies, résultats et modes Test ou Scénario puis demande, sauf option False, une mise à jour normale par le service Gantt commun. Encadre l'opération dans le workflow de planning et signale les erreurs sans annuler les nettoyages déjà réalisés.
Public Sub GanttSimulation_ResetToNormal( _
    Optional ByVal refreshDisplayIfNeeded As Boolean = True)

    Dim perfScope As clsPerfScope
    Dim workflowStarted As Boolean
    Dim dragPaused As Boolean
    Dim mutationCount As Long
    Dim refreshCount As Long
    Dim resetErrNumber As Long
    Dim resetErrDescription As String

    Set perfScope = Profiler_BeginScope("GanttSimulation_ResetToNormal", "Gantt Simulation")
    On Error GoTo SafeExit

    workflowStarted = EnsurePlanningWorkflowStarted("GanttSimulation_ResetToNormal")

    If refreshDisplayIfNeeded Then
        GanttDrag_PauseForLifecycle
        dragPaused = True
    End If

    mutationCount = mutationCount + GanttSheetLayout_ClearTestInputs()

    If GanttSimulation_ClearResultsIfAny() Then
        mutationCount = mutationCount + 1
    End If

    If Trim$(GanttLive_GetPendingRenderMode()) <> "" Then
        GanttLive_ClearTestRenderRequest
        mutationCount = mutationCount + 1
    End If

    If Trim$(GanttLive_GetActiveSimulationMode()) <> "" Or _
       GanttTestAnalyticsSnapshot_IsCurrent() Then
        GanttLive_ClearActiveSimulationMode
        mutationCount = mutationCount + 1
    End If

    If GetGanttPreserveTestInputs() Then
        SetGanttPreserveTestInputs False
        mutationCount = mutationCount + 1
    End If

    If refreshDisplayIfNeeded Then
        If Not EnsureGanttForCurrentPlanning(GANTT_ENSURE_LOCAL_UPDATE, "GanttSimulation_ResetToNormal") Then
            Err.Raise 5, "GanttSimulation_ResetToNormal", PlanningMessageText_Format("GANTT.ERROR.RESET_NOT_READY")
        End If
        refreshCount = 1
    End If

SafeExit:
    resetErrNumber = Err.Number
    resetErrDescription = Err.Description

    Profiler_RecordOperation "GanttSimulationResetMutations", mutationCount, 0#
    Profiler_RecordOperation "GanttSimulationResetRefreshes", refreshCount, 0#

    If workflowStarted Then EndPlanningWorkflow

    If dragPaused Then
        On Error Resume Next
        GanttDrag_ReconcileWatchState
        On Error GoTo 0
    End If

    If resetErrNumber <> 0 Then
        CalcBridge_ShowSingleConsoleMessage "STOP", "COMMON.ERROR.GANTT_RESET", _
            TextCatalog_Arguments("Details", resetErrDescription)
    End If

End Sub

' Indique si un mode de simulation demandé ou actif, ou une capture analytique de test, subsiste ; ne contrôle pas directement les formes visibles.
Private Function GanttSimulation_HasRenderedSimulationState() As Boolean

    GanttSimulation_HasRenderedSimulationState = _
        (Trim$(GanttLive_GetPendingRenderMode()) <> "") Or _
        (Trim$(GanttLive_GetActiveSimulationMode()) <> "") Or _
        GanttTestAnalyticsSnapshot_IsCurrent()

End Function


