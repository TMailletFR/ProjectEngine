Attribute VB_Name = "mod_MacroGuard"
Option Explicit

' Nom et mission : mod_MacroGuard transporte l'état d'une macro planning et sa demande d'abandon entre les services appelés.
' Responsabilité : mémoriser le motif bilingue d'arrêt, rendre cet arrêt consultable et éviter la répétition de son message final.
' Entrées : début et fin d'opération, origine du refus, clé de message et arguments de diagnostic.
' Sorties : indicateurs d'exécution et d'abandon, erreur levée sur demande et message STOP présenté une seule fois.
' Interactions : le contexte planning suit l'opération ; WorkflowCommand observe le blocage ; le catalogue traduit le motif et la console l'affiche.
' Limites : ne restaure pas les données et ne bloque pas à lui seul un second appel à BeginMacroRun ; la demande d'arrêt désactive les événements Excel mais leur restauration relève de l'appelant.


'===============================================================================
' DOMAINE / DOMAIN : Shared Infrastructure
'
' FR
' Protege les macros contre les executions concurrentes et transporte les demandes d'abandon.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Protects macros from concurrent execution and carries abort requests.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : BeginMacroRun, EndMacroRun, RequestMacroAbortKey, IsMacroRunActive, IsMacroAbortRequested, AbortIfRequested, ShowAbortMessageOnce
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private gMacroRunActive As Boolean
Private gMacroAbortRequested As Boolean
Private gMacroAbortSource As String
Private gMacroAbortMessageFR As String
Private gMacroAbortMessageEN As String
Private gMacroAbortPopupShown As Boolean

' Marque une macro active, réinitialise tout ancien motif d'abandon et ouvre son contexte d'opération planning.
Public Sub BeginMacroRun(Optional ByVal sourceName As String = "")
    gMacroRunActive = True
    gMacroAbortRequested = False
    gMacroAbortSource = sourceName
    gMacroAbortMessageFR = ""
    gMacroAbortMessageEN = ""
    gMacroAbortPopupShown = False
    BeginPlanningWorkflow sourceName
End Sub

' Ferme le contexte planning et la session d'événements, puis efface l'état et les messages de la macro terminée.
Public Sub EndMacroRun()
    EndPlanningWorkflow
    gMacroRunActive = False
    gMacroAbortRequested = False
    gMacroAbortSource = ""
    gMacroAbortMessageFR = ""
    gMacroAbortMessageEN = ""
    gMacroAbortPopupShown = False
    EndPlanningEventRun
End Sub

' Mémorise un motif d'abandon déjà traduit, signale STOP au suivi de commande et désactive les événements pour contenir une cascade d'erreurs.
Private Sub MacroGuard_RequestResolvedAbort( _
    ByVal sourceName As String, _
    ByVal frText As String, _
    ByVal enText As String)

    gMacroAbortRequested = True
    WorkflowCommand_Observe "STOP"
    gMacroAbortSource = sourceName
    gMacroAbortMessageFR = frText
    gMacroAbortMessageEN = enText

    On Error Resume Next
    Application.EnableEvents = False
    On Error GoTo 0
End Sub


' Résout le motif d'arrêt dans les deux langues à partir d'une clé du catalogue puis le transmet à l'état d'abandon commun.
Public Sub RequestMacroAbortKey( _
    ByVal sourceName As String, _
    ByVal messageKey As String, _
    Optional ByVal namedArguments As Variant)

    Dim resolvedArguments As Object

    If IsObject(namedArguments) Then Set resolvedArguments = namedArguments

    MacroGuard_RequestResolvedAbort sourceName, _
        TextCatalog_Format(messageKey, TEXT_LANGUAGE_FR, resolvedArguments), _
        TextCatalog_Format(messageKey, TEXT_LANGUAGE_EN, resolvedArguments)

End Sub

' Permet aux événements et services de savoir si une macro a déclaré une exécution active.
Public Function IsMacroRunActive() As Boolean
    IsMacroRunActive = gMacroRunActive
End Function

' Permet aux étapes d'une macro de consulter une demande d'abandon sans encore lever d'erreur.
Public Function IsMacroAbortRequested() As Boolean
    IsMacroAbortRequested = gMacroAbortRequested
End Function

' Convertit une demande d'abandon mémorisée en erreur VBA avec le motif bilingue et l'origine de l'étape appelante.
Public Sub AbortIfRequested(Optional ByVal sourceName As String = "")

    If Not gMacroAbortRequested Then Exit Sub

    If Trim$(sourceName) <> "" Then
        Err.Raise vbObjectError + 2901, sourceName, _
            BiMsg(gMacroAbortMessageFR, gMacroAbortMessageEN)
    Else
        Err.Raise vbObjectError + 2901, "MacroAbort", _
            BiMsg(gMacroAbortMessageFR, gMacroAbortMessageEN)
    End If

End Sub

' Présente le motif d'abandon dans la console une seule fois pour l'exécution déclarée, même si plusieurs étapes demandent son affichage.
Public Sub ShowAbortMessageOnce()

    Dim consoleMessages As Collection

    If Not gMacroAbortRequested Then Exit Sub
    If gMacroAbortPopupShown Then Exit Sub

    gMacroAbortPopupShown = True

    Set consoleMessages = New Collection

    CalcBridge_AddConsoleMessage consoleMessages, "STOP", _
        BiMsg(gMacroAbortMessageFR, gMacroAbortMessageEN)

    CalcBridge_ShowPlanningConsole consoleMessages

End Sub



