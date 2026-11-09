Attribute VB_Name = "mod_GanttLockTrace"
Option Explicit

' Nom et mission : mod_GanttLockTrace fournit une trace optionnelle de la validation des hypothèses Gantt dans le planning.
' Responsabilité : numérote et horodate les étapes LOCK et peut suspendre la présentation de console pendant un test instrumenté explicite.
' Entrées : chemin du fichier de trace, messages d'étape et collection de messages à présenter.
' Sorties : lignes ajoutées au fichier texte et présentation normale ou suppression instrumentée de la console.
' Interactions : reçoit les étapes du service de validation Gantt et délègue l'affichage normal à CalcBridge_ShowPlanningConsole.
' Limites : ne réalise ni validation des hypothèses ni écriture WBS ; la suppression de console est réservée aux tests instrumentés et reste inactive sans trace active.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Capture les checkpoints techniques du domaine lorsque la trace est explicitement activee.
' Est desactive par defaut et ne modifie pas le workflow trace.
'
' EN
' Captures domain technical checkpoints when tracing is explicitly enabled.
' Is disabled by default and does not alter the traced workflow.
'
' CONTRATS / CONTRACTS : GanttLockTrace_Begin, GanttLockTrace_End, GanttLockTrace_IsEnabled, GanttLockTrace_SetSuppressConsole, GanttLockTrace_ShowConsole, GanttLockTrace_Log
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private gLockTraceEnabled As Boolean
Private gLockTracePath As String
Private gLockTraceCounter As Long
Private gLockTraceSuppressConsole As Boolean

' Ouvre une session logique de trace LOCK sur un chemin non vide, remet la numérotation à zéro et désactive toute suppression de console antérieure.
Public Sub GanttLockTrace_Begin(ByVal outputPath As String)

    gLockTracePath = outputPath
    gLockTraceCounter = 0
    gLockTraceSuppressConsole = False
    gLockTraceEnabled = (Len(Trim$(outputPath)) > 0)

    If gLockTraceEnabled Then
        GanttLockTrace_WriteRaw "TRACE 00 - Begin LOCK trace"
    End If

End Sub

' Ajoute une marque de fin puis désactive la trace et l'option de suppression de console de la campagne.
Public Sub GanttLockTrace_End()

    If gLockTraceEnabled Then
        GanttLockTrace_WriteRaw "TRACE END - End LOCK trace"
    End If

    gLockTraceEnabled = False
    gLockTracePath = vbNullString
    gLockTraceSuppressConsole = False

End Sub

' Indique si une session de trace LOCK est actuellement active.
Public Function GanttLockTrace_IsEnabled() As Boolean

    GanttLockTrace_IsEnabled = gLockTraceEnabled

End Function

' Configure la suppression de console pour un test instrumenté explicite ; son effet d'affichage exige également une trace active.
Public Sub GanttLockTrace_SetSuppressConsole(ByVal enabled As Boolean)

    gLockTraceSuppressConsole = enabled
    GanttLockTrace_Log "Suppress console set to " & CStr(enabled)

End Sub

' Affiche normalement les messages ; uniquement lorsque trace et suppression de test sont actives, inscrit l'affichage sauté au lieu d'ouvrir la console.
Public Sub GanttLockTrace_ShowConsole(ByVal messages As Collection, ByVal checkpoint As String)

    If gLockTraceEnabled And gLockTraceSuppressConsole Then
        GanttLockTrace_Log checkpoint & ": CalcBridge_ShowPlanningConsole skipped by instrumented smoke"
        Exit Sub
    End If

    CalcBridge_ShowPlanningConsole messages

End Sub

' Ajoute un point de contrôle numéroté à la session active, sans effet lorsque la trace est désactivée.
Public Sub GanttLockTrace_Log(ByVal message As String)

    If Not gLockTraceEnabled Then Exit Sub

    gLockTraceCounter = gLockTraceCounter + 1
    GanttLockTrace_WriteRaw "TRACE " & Format$(gLockTraceCounter, "000") & " - " & message

End Sub

' Ajoute une ligne horodatée au fichier choisi et ignore les erreurs de trace pour ne pas interrompre le traitement instrumenté.
Private Sub GanttLockTrace_WriteRaw(ByVal message As String)

    Dim f As Integer

    If Len(Trim$(gLockTracePath)) = 0 Then Exit Sub

    On Error Resume Next
    f = FreeFile
    Open gLockTracePath For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & message
    Close #f
    On Error GoTo 0

End Sub
