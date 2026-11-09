Attribute VB_Name = "mod_GanttSimulationState"
Option Explicit

' Nom et mission : mod_GanttSimulationState mémorise le mode de simulation demandé ou actif dans le Gantt.
' Responsabilité : distingue la demande du prochain rendu TEST ou SCENARIO du mode de simulation déjà actif en session.
' Entrées : demandes des services de test, scénario et remise à zéro, état des analyses simulées et conservation des saisies de test.
' Sorties : indicateurs de mode consultés par le calcul et le rendu ; effacement de l'instantané analytique à la sortie du mode actif.
' Interactions : les services Gantt consomment la demande ; GanttTestAnalyticsSnapshot conserve les analyses simulées et le service de remise à zéro consulte ces états.
' Limites : ne calcule pas de dates et ne dessine rien ; ces indicateurs en mémoire ne suffisent pas à prouver que l'affichage physique est à jour.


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
' CONTRATS / CONTRACTS : GanttLive_RequestTestRender, GanttLive_RequestScenarioRender, GanttLive_ClearTestRenderRequest, GanttLive_IsTestRenderRequested, GanttLive_GetPendingRenderMode, GanttLive_SetActiveSimulationMode, GanttLive_ClearActiveSimulationMode, GanttLive_GetActiveSimulationMode
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private gPendingRenderMode As String
Private gActiveSimulationMode As String

' Enregistre TEST comme mode demandé pour le prochain rendu Gantt.
Public Sub GanttLive_RequestTestRender()
    gPendingRenderMode = "TEST"
End Sub

' Enregistre SCENARIO comme mode demandé pour le prochain rendu commun.
Public Sub GanttLive_RequestScenarioRender()
    gPendingRenderMode = "SCENARIO"
End Sub

' Efface toute demande de rendu simulé en attente, qu'elle concerne un test ou un scénario.
Public Sub GanttLive_ClearTestRenderRequest()
    gPendingRenderMode = ""
End Sub

' Indique si une demande de rendu simulé est présente ; le résultat couvre aussi SCENARIO malgré le nom historique.
Public Function GanttLive_IsTestRenderRequested() As Boolean
    GanttLive_IsTestRenderRequested = (Trim$(gPendingRenderMode) <> "")
End Function

' Fournit le mode demandé normalisé pour que les consommateurs choisissent leurs données de rendu.
Public Function GanttLive_GetPendingRenderMode() As String
    GanttLive_GetPendingRenderMode = UCase$(Trim$(gPendingRenderMode))
End Function

' Mémorise le mode actif en majuscules sans vérifier qu'il appartient à une liste de valeurs autorisées.
Public Sub GanttLive_SetActiveSimulationMode(ByVal modeName As String)
    gActiveSimulationMode = UCase$(Trim$(modeName))
End Sub

' Efface le mode actif et l'instantané d'analyses simulées, sans supprimer la demande de rendu en attente.
Public Sub GanttLive_ClearActiveSimulationMode()
    gActiveSimulationMode = ""
    GanttTestAnalyticsSnapshot_Clear
End Sub

' Expose le mode de simulation actif en session sous une forme normalisée.
Public Function GanttLive_GetActiveSimulationMode() As String
    GanttLive_GetActiveSimulationMode = UCase$(Trim$(gActiveSimulationMode))
End Function

' Recherche tout état de simulation encore présent : demande, mode actif, analyses courantes ou conservation des saisies de test.
Public Function GanttLive_HasActiveSimulationRuntimeState() As Boolean

    GanttLive_HasActiveSimulationRuntimeState = _
        (Trim$(GanttLive_GetPendingRenderMode()) <> "") Or _
        (Trim$(GanttLive_GetActiveSimulationMode()) <> "") Or _
        GanttTestAnalyticsSnapshot_IsCurrent() Or _
        GetGanttPreserveTestInputs()

End Function


' Indique si le mode actif enregistré est précisément SCENARIO.
Public Function GanttLive_IsScenarioActive() As Boolean
    GanttLive_IsScenarioActive = (UCase$(Trim$(gActiveSimulationMode)) = "SCENARIO")
End Function

' Indique si le mode actif enregistré est précisément TEST.
Public Function GanttLive_IsLiveTestActive() As Boolean
    GanttLive_IsLiveTestActive = (UCase$(Trim$(gActiveSimulationMode)) = "TEST")
End Function

