Attribute VB_Name = "mod_GanttSimulationRenderFlow"
Option Explicit

' Nom et mission : mod_GanttSimulationRenderFlow regroupe deux sorties de simulation liées à la présentation Gantt.
' Responsabilité : relâche la conservation des saisies TEST et, selon la sortie utilisée, retire la demande de rendu ou réactive la feuille Gantt.
' Entrées : appel de sortie des services de simulation et éventuelle feuille Gantt fournie.
' Sorties : conservation des saisies désactivée, demande de rendu éventuellement effacée et feuille éventuellement activée.
' Interactions : utilise les contrats d'état de GanttViewState et GanttSimulationState ; est appelé par les services TEST ou SCENARIO.
' Limites : ne dessine rien, ne lance pas de refresh, n'efface pas les résultats de simulation et ne restaure pas à lui seul un état métier antérieur.


' Relâche la conservation des saisies TEST puis active la feuille fournie si elle existe ; ne relance pas le rendu et n'annule pas les données de simulation.
Public Sub GanttLive_AbortTestEngine(ByVal wsGantt As Worksheet)

    SetGanttPreserveTestInputs False

    If Not wsGantt Is Nothing Then
        wsGantt.Activate
    End If

End Sub

' Désactive la conservation des saisies et efface la demande de rendu simulé en attente après une sortie en erreur, sans reconstruire le Gantt.
Public Sub GanttLive_SafeExit_TestEngine()

    SetGanttPreserveTestInputs False
    GanttLive_ClearTestRenderRequest

End Sub
