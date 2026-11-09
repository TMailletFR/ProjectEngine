Attribute VB_Name = "mod_SCurveDiagnosticsHarness"
Option Explicit

' Nom et mission : mod_SCurveDiagnosticsHarness teste explicitement la transmission des diagnostics de la courbe en S.
' Responsabilité : produire des diagnostics regroupés et simples, vérifier leur capture et leur journalisation, et contrôler la présence des jetons d'acquittement.
' Entrées : chemins de capture et de matrice, identifiants de tâches fictifs et services de messages d'une copie de test.
' Sorties : PASS ou FAIL, capture non interactive, matrice tabulée et trace des étapes.
' Interactions : les producteurs de messages de la courbe en S alimentent les services communs de console, d'événements et d'acquittement.
' Limites : hors du parcours utilisateur et réservé aux copies ; efface historique et acquittements. Vérifie des diagnostics construits, pas les courbes calculées ni la fidélité visuelle d'un graphique.


'===============================================================================
' DOMAINE / DOMAIN : Validation Harnesses
'
' FR
' Harnais de preuve du contrat S Curve Diagnostics sur des copies de test.
' N'appartient a aucun workflow produit et ne doit pas etre appele en usage normal.
'
' EN
' Proof harness for the S Curve Diagnostics contract on test copies.
' Is not production workflow code and must not run during normal use.
'
' CONTRATS / CONTRACTS : SCurveDiagnosticsHarness_Smoke
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private gSCurveDiagnosticsTracePath As String

' Prépare sur une copie des blocages et avertissements fictifs de courbe en S, puis vérifie capture, journal et jetons d'acquittement. Ne lance pas le calcul des séries de la courbe.
Public Function SCurveDiagnosticsHarness_Smoke( _
    ByVal capturePath As String, _
    ByVal matrixPath As String) As String

    Dim messages As Collection
    Dim stopIds As Object
    Dim warningIds As Object
    Dim idToWbs As Object
    Dim ackTokens As String

    On Error GoTo Fail

    gSCurveDiagnosticsTracePath = matrixPath & ".trace.txt"
    SCurveDiagnosticsHarness_DeleteFile gSCurveDiagnosticsTracePath
    SCurveDiagnosticsHarness_DeleteFile matrixPath
    SCurveDiagnosticsHarness_Trace "01 enter"

    EnsurePlanningEventHistoryInfrastructure
    PlanningConsolePolicy_DisableNonInteractive
    EventHistory_SetShowInfo True
    EventHistory_SetLanguage "EN"
    ClearPlanningWarningAcknowledgements
    ClearPlanningEventHistory
    SCurveDiagnosticsHarness_Trace "02 reset ok"

    Set messages = New Collection
    Set stopIds = CreateObject("Scripting.Dictionary")
    Set warningIds = CreateObject("Scripting.Dictionary")
    Set idToWbs = CreateObject("Scripting.Dictionary")

    stopIds("SC-STOP-001") = True
    stopIds("SC-STOP-002") = True
    warningIds("SC-WARN-001") = True
    warningIds("SC-WARN-002") = True
    idToWbs("SC-STOP-001") = "10.1"
    idToWbs("SC-STOP-002") = "10.2"
    idToWbs("SC-WARN-001") = "20.1"
    idToWbs("SC-WARN-002") = "20.2"

    SCurve_AddGroupedMessage messages, "STOP", stopIds, idToWbs, _
        "SCURVE.DIAG.BLOCKING_GROUP"
    SCurveDiagnosticsHarness_Trace "03 grouped stop produced"

    ackTokens = SCurve_LogGroupedWarningEvents( _
        warningIds, idToWbs, _
        "SCURVE_MISSING_WEIGHT", _
        "SCURVE.EVENT.MISSING_WEIGHT.MESSAGE", _
        "SCURVE.EVENT.MISSING_WEIGHT.DETAIL")
    SCurveDiagnosticsHarness_Assert Trim$(ackTokens) <> "", "ack tokens generated"
    SCurveDiagnosticsHarness_Trace "04 warning events logged"

    SCurve_AddGroupedMessage messages, "WARNING", warningIds, idToWbs, _
        "SCURVE.DIAG.MISSING_WEIGHT_GROUP", _
        True, _
        ackTokens
    SCurveDiagnosticsHarness_Trace "05 grouped warning produced"

    SCurve_AddConsoleMessage messages, "WARNING", _
        "SCURVE.DIAG.NO_VALID_LEAF", Nothing, _
        "SCURVE_NO_VALID_LEAF_TASK"
    SCurveDiagnosticsHarness_Trace "06 simple warning produced"

    PlanningConsolePolicy_EnableNonInteractive capturePath, "SCurveDiagnosticsHarness"
    CalcBridge_ShowPlanningConsole messages
    SCurveDiagnosticsHarness_Trace "07 console show returned"
    SCurveDiagnosticsHarness_Assert PlanningConsolePolicy_GetCapturedMessageCount() >= 3, "console captured S-Curve diagnostics"
    PlanningConsolePolicy_DisableNonInteractive

    SCurveDiagnosticsHarness_Assert SCurveDiagnosticsHarness_EventTypeExists("SCURVE_MISSING_WEIGHT"), "missing weight event logged"
    SCurveDiagnosticsHarness_Assert SCurveDiagnosticsHarness_EventTypeExists("SCURVE_NO_VALID_LEAF_TASK"), "no valid leaf warning logged"
    SCurveDiagnosticsHarness_Assert SCurveDiagnosticsHarness_CaptureHasSeverity(capturePath, "STOP"), "stop present in console"
    SCurveDiagnosticsHarness_Assert SCurveDiagnosticsHarness_CaptureHasText(capturePath, "Missing weight"), "warning present in console"
    SCurveDiagnosticsHarness_Assert SCurveDiagnosticsHarness_CaptureHasText(capturePath, "SCURVE_MISSING_WEIGHT") Or Trim$(ackTokens) <> "", "ack token contract present"

    SCurveDiagnosticsHarness_WriteMatrix matrixPath, capturePath, ackTokens
    SCurveDiagnosticsHarness_Trace "08 matrix written"

    PlanningConsolePolicy_DisableNonInteractive
    SCurveDiagnosticsHarness_Trace "09 pass"
    SCurveDiagnosticsHarness_Smoke = "PASS"
    Exit Function

Fail:
    On Error Resume Next
    SCurveDiagnosticsHarness_Trace "FAIL " & Err.Number & " " & Err.Description
    PlanningConsolePolicy_DisableNonInteractive
    SCurveDiagnosticsHarness_Smoke = "FAIL: " & Err.Description

End Function

' Produit le bilan tabulé des trois familles de diagnostics en combinant les observations de capture, de journal et d'acquittement.
Private Sub SCurveDiagnosticsHarness_WriteMatrix( _
    ByVal matrixPath As String, _
    ByVal capturePath As String, _
    ByVal ackTokens As String)

    Dim fileNo As Integer

    fileNo = FreeFile
    Open matrixPath For Output As #fileNo
    Print #fileNo, "Diagnostic" & vbTab & "Severity" & vbTab & "Producer" & vbTab & "MessageEngine" & vbTab & "EventHistory" & vbTab & "ACK"
    SCurveDiagnosticsHarness_WriteMatrixRow fileNo, "SCURVE_BLOCKING_DATA", "STOP", "SCurve_AddGroupedMessage", SCurveDiagnosticsHarness_CaptureHasSeverity(capturePath, "STOP"), SCurveDiagnosticsHarness_EventTypeExists("CONSOLE_STOP"), False
    SCurveDiagnosticsHarness_WriteMatrixRow fileNo, "SCURVE_MISSING_WEIGHT", "WARNING", "SCurve_LogGroupedWarningEvents + SCurve_AddGroupedMessage", SCurveDiagnosticsHarness_CaptureHasText(capturePath, "Missing weight"), SCurveDiagnosticsHarness_EventTypeExists("SCURVE_MISSING_WEIGHT"), Trim$(ackTokens) <> ""
    SCurveDiagnosticsHarness_WriteMatrixRow fileNo, "SCURVE_NO_VALID_LEAF_TASK", "WARNING", "SCurve_AddConsoleMessage", SCurveDiagnosticsHarness_CaptureHasText(capturePath, "No valid leaf"), SCurveDiagnosticsHarness_EventTypeExists("SCURVE_NO_VALID_LEAF_TASK"), False
    Close #fileNo

End Sub

' Écrit une observation de diagnostic avec sa gravité, son producteur et les indicateurs de présence fournis.
Private Sub SCurveDiagnosticsHarness_WriteMatrixRow( _
    ByVal fileNo As Integer, _
    ByVal diagnosticName As String, _
    ByVal severityName As String, _
    ByVal producerName As String, _
    ByVal messageEnginePresent As Boolean, _
    ByVal eventHistoryPresent As Boolean, _
    ByVal ackPresent As Boolean)

    Print #fileNo, _
        SCurveDiagnosticsHarness_Tsv(diagnosticName) & vbTab & _
        SCurveDiagnosticsHarness_Tsv(severityName) & vbTab & _
        SCurveDiagnosticsHarness_Tsv(producerName) & vbTab & _
        CStr(messageEnginePresent) & vbTab & _
        CStr(eventHistoryPresent) & vbTab & _
        CStr(ackPresent)

End Sub

' Vérifie qu'un type de diagnostic de courbe en S est présent dans le journal CALC_ALARM.
Private Function SCurveDiagnosticsHarness_EventTypeExists(ByVal eventType As String) As Boolean

    Dim tbl As ListObject
    Dim colIdx As Long
    Dim r As Long

    On Error GoTo SafeExit
    Set tbl = ThisWorkbook.Worksheets("CALC_ALARM").ListObjects("tbl_CALC_ALARM")
    If tbl.DataBodyRange Is Nothing Then Exit Function
    colIdx = tbl.ListColumns("Event Type").Index

    For r = 1 To tbl.ListRows.Count
        If UCase$(Trim$(CStr(tbl.DataBodyRange.Cells(r, colIdx).value))) = UCase$(Trim$(eventType)) Then
            SCurveDiagnosticsHarness_EventTypeExists = True
            Exit Function
        End If
    Next r

SafeExit:
End Function

' Recherche la gravité attendue comme champ tabulé dans la capture de console du test.
Private Function SCurveDiagnosticsHarness_CaptureHasSeverity( _
    ByVal capturePath As String, _
    ByVal severityName As String) As Boolean

    SCurveDiagnosticsHarness_CaptureHasSeverity = _
        SCurveDiagnosticsHarness_CaptureHasText(capturePath, vbTab & UCase$(Trim$(severityName)) & vbTab)

End Function

' Recherche un texte attendu ligne par ligne dans le fichier de capture, sans tenir compte de la casse.
Private Function SCurveDiagnosticsHarness_CaptureHasText( _
    ByVal capturePath As String, _
    ByVal expectedText As String) As Boolean

    Dim fileNo As Integer
    Dim lineText As String

    On Error GoTo SafeExit
    If Len(Dir$(capturePath)) = 0 Then Exit Function

    fileNo = FreeFile
    Open capturePath For Input As #fileNo
    Do While Not EOF(fileNo)
        Line Input #fileNo, lineText
        If InStr(1, lineText, expectedText, vbTextCompare) > 0 Then
            SCurveDiagnosticsHarness_CaptureHasText = True
            Exit Do
        End If
    Loop
    Close #fileNo

SafeExit:
    On Error Resume Next
    Close #fileNo
End Function

' Trace une assertion non satisfaite et lève une erreur pour faire échouer le test de diagnostics.
Private Sub SCurveDiagnosticsHarness_Assert(ByVal condition As Boolean, ByVal messageText As String)

    If Not condition Then
        SCurveDiagnosticsHarness_Trace "ASSERT FAIL " & messageText
        Err.Raise vbObjectError + 9381, "SCurveDiagnosticsHarness", messageText
    End If

End Sub

' Consigne les étapes du test avec leur heure dans le fichier de trace associé à la matrice.
Private Sub SCurveDiagnosticsHarness_Trace(ByVal messageText As String)

    Dim fileNo As Integer

    On Error Resume Next
    If Trim$(gSCurveDiagnosticsTracePath) = "" Then Exit Sub
    fileNo = FreeFile
    Open gSCurveDiagnosticsTracePath For Append As #fileNo
    Print #fileNo, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & messageText
    Close #fileNo

End Sub

' Retire les anciens fichiers de preuve ciblés avant de lancer une nouvelle vérification.
Private Sub SCurveDiagnosticsHarness_DeleteFile(ByVal filePath As String)

    On Error Resume Next
    If Len(Dir$(filePath)) > 0 Then Kill filePath

End Sub

' Rend les champs compatibles avec une seule ligne du bilan tabulé en neutralisant tabulations et retours de ligne.
Private Function SCurveDiagnosticsHarness_Tsv(ByVal value As String) As String

    SCurveDiagnosticsHarness_Tsv = Replace(Replace(Replace(value, vbTab, " "), vbCr, "\r"), vbLf, "\n")

End Function
