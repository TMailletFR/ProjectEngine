Attribute VB_Name = "mod_WorksheetEvents"
Option Explicit

' Nom et mission : mod_WorksheetEvents répartit les changements de cellules du classeur vers les services responsables de chaque feuille.
' Responsabilité : filtre les événements étrangers au classeur et choisit le traitement WBS, Gantt, tableau de bord, contraintes, Finance ou historique.
' Entrées : feuille et plage modifiées transmises par la gestion commune des événements Excel.
' Sorties : appels aux gestionnaires de domaine ; invalidation des résultats de commande pour les changements WBS et contraintes et observation du tutoriel WBS.
' Interactions : clsAppEvents lui transmet les changements ; Finance peut prendre en charge une feuille de dépenses avant le choix par nom.
' Limites : ne possède aucune règle de calcul ni de rendu ; chaque service appelé conserve la responsabilité de sa validation et de ses effets métier.


' Écarte les changements hors ThisWorkbook, laisse Finance traiter ses feuilles de dépenses puis distribue l'événement au service de la feuille. Signale aussi les entrées WBS ou contraintes modifiées et les éditions observées par le tutoriel.
Public Sub Handle_Worksheet_Change(ByVal Sh As Object, ByVal target As Range)

    If Sh Is Nothing Then Exit Sub
    If target Is Nothing Then Exit Sub
    If Not (Sh.parent Is ThisWorkbook) Then Exit Sub
    If Finance_ExpenseSheetChanged(Sh, target) Then Exit Sub

    Select Case CStr(Sh.name)
        Case "WBS"
            WorkflowCommand_InputsChanged
            Handle_WBS_Change Sh, target
            ProjectWelcome_ObserveTutorialEdit Sh, target
        Case "GANTT"
            Handle_Gantt_Change Sh, target
        Case "DASHBOARD"
            Dashboard_HandleSnapshotSelectionChange Sh, target
        Case "CONSTRAINTS"
            WorkflowCommand_InputsChanged
            Handle_Constraints_Change Sh, target
        Case "FINANCE", "FINANCE SUMMARY"
            Handle_Finance_Change Sh, target
        Case "CALC_ALARM", "EVENT_HISTORY", "EVENT_ACK"
            Handle_EventHistory_Change Sh, target
    End Select

End Sub


