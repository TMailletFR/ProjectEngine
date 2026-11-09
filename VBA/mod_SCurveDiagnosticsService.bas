Attribute VB_Name = "mod_SCurveDiagnosticsService"
Option Explicit

' Nom et mission : mod_SCurveDiagnosticsService prépare les diagnostics des courbes en S pour la console et l'historique.
' Responsabilité : compose messages simples ou groupés, journalise les avertissements par tâche et rassemble leurs références d'acquittement.
' Entrées : clés de textes, sévérité, identifiants concernés, correspondance WBS et éventuels reçus d'historique.
' Sorties : messages ajoutés à la collection appelante, événements journalisés et jetons d'acquittement.
' Interactions : réutilise TextCatalog, PlanningMessageText, les constructeurs CalcBridge et le journal commun EventHistory.
' Limites : ne décide pas quelles tâches sont admissibles aux courbes et ne modifie ni poids ni dates ; ces règles restent dans le moteur SCurve.


' Ajoute à la collection de l'appelant un diagnostic traduit de courbe en S avec ses arguments et son éventuelle identité d'événement.
Public Sub SCurve_AddConsoleMessage( _
    ByVal consoleMessages As Collection, _
    ByVal msgType As String, _
    ByVal messageKey As String, _
    Optional ByVal namedArguments As Object = Nothing, _
    Optional ByVal eventType As String = "", _
    Optional ByVal eventHash As String = "")

    If consoleMessages Is Nothing Then Exit Sub

    CalcBridge_AddConsoleMessage consoleMessages, msgType, _
        PlanningMessageText_Format(messageKey, namedArguments, namedArguments), _
        False, _
        eventType, _
        eventHash

End Sub

' Confie au constructeur commun un diagnostic regroupant les tâches concernées, leur WBS et les références d'acquittement ; n'ajoute rien pour un groupe vide.
Public Sub SCurve_AddGroupedMessage( _
    ByVal consoleMessages As Collection, _
    ByVal msgType As String, _
    ByVal idsDict As Object, _
    ByVal idToWbs As Object, _
    ByVal messageKey As String, _
    Optional ByVal historyHandled As Boolean = False, _
    Optional ByVal ackTokens As String = "", _
    Optional ByVal memberReceipts As Object = Nothing)

    If consoleMessages Is Nothing Then Exit Sub
    If idsDict Is Nothing Then Exit Sub
    If idsDict.Count = 0 Then Exit Sub

    CalcBridge_AddGroupedConsoleMessage consoleMessages, msgType, idsDict, idToWbs, _
        messageKey, ackTokens, memberReceipts

End Sub

' Journalise un avertissement bilingue par tâche avec identité stable, conserve éventuellement son reçu et retourne les jetons nécessaires à l'acquittement du groupe.
Public Function SCurve_LogGroupedWarningEvents( _
    ByVal idsDict As Object, _
    ByVal idToWbs As Object, _
    ByVal eventType As String, _
    ByVal messageKey As String, _
    ByVal detailsKey As String, _
    Optional ByVal receiptsById As Object = Nothing) As String

    Dim key As Variant
    Dim idVal As String
    Dim wbsVal As String
    Dim eventHash As String
    Dim tokens As String
    Dim frMessage As String
    Dim enMessage As String
    Dim frDetails As String
    Dim enDetails As String
    Dim receipt As Object

    If idsDict Is Nothing Then Exit Function
    frMessage = TextCatalog_Get(messageKey, TEXT_LANGUAGE_FR)
    enMessage = TextCatalog_Get(messageKey, TEXT_LANGUAGE_EN)
    frDetails = TextCatalog_Get(detailsKey, TEXT_LANGUAGE_FR)
    enDetails = TextCatalog_Get(detailsKey, TEXT_LANGUAGE_EN)

    For Each key In idsDict.Keys
        idVal = Trim$(CStr(key))
        If idVal <> "" Then
            wbsVal = vbNullString
            If Not idToWbs Is Nothing Then
                If idToWbs.Exists(idVal) Then wbsVal = CStr(idToWbs(idVal))
            End If

            eventHash = BuildPlanningEventIdentityV2( _
                "WARNING", eventType, "TASK", idVal)

            Set receipt = LogPlanningEvent( _
                "WARNING", _
                eventType, _
                eventHash, _
                frMessage, _
                enMessage, _
                frDetails, _
                enDetails, _
                "Run_SCurve_Engine", _
                "SCURVE", _
                "tbl_SCURVE", _
                idVal, _
                wbsVal, _
                vbNullString, _
                False)
            If Not receiptsById Is Nothing Then Set receiptsById(idVal) = receipt

            If tokens <> "" Then tokens = tokens & ";"
            tokens = tokens & BuildPlanningWarningAckToken(eventType, eventHash)
        End If
    Next key

    SCurve_LogGroupedWarningEvents = tokens

End Function

' Compose une liste abrégée d'identifiants et indique combien d'éléments supplémentaires ne sont pas affichés.
Private Function SCurveDiagnostics_BuildInlineList(ByVal idsDict As Object, ByVal maxItems As Long) As String

    Dim result As String
    Dim key As Variant
    Dim countShown As Long
    Dim totalCount As Long

    result = ""
    countShown = 0
    totalCount = idsDict.Count

    For Each key In idsDict.Keys
        countShown = countShown + 1
        If countShown <= maxItems Then
            If result <> "" Then result = result & " / "
            result = result & CStr(key)
        Else
            Exit For
        End If
    Next key

    If totalCount > maxItems Then
        result = result & " / +" & CStr(totalCount - maxItems)
    End If

    SCurveDiagnostics_BuildInlineList = result

End Function

' Compose une liste abrégée de codes WBS pour les identifiants concernés, avec un tiret pour une correspondance manquante et le nombre d'éléments omis.
Private Function SCurveDiagnostics_BuildInlineWBSList(ByVal idsDict As Object, ByVal idToWbs As Object, ByVal maxItems As Long) As String

    Dim result As String
    Dim key As Variant
    Dim countShown As Long
    Dim totalCount As Long
    Dim itemText As String

    result = ""
    countShown = 0
    totalCount = idsDict.Count

    For Each key In idsDict.Keys
        countShown = countShown + 1
        If countShown <= maxItems Then
            If Not idToWbs Is Nothing Then
                If idToWbs.Exists(CStr(key)) Then
                    itemText = CStr(idToWbs(CStr(key)))
                Else
                    itemText = "-"
                End If
            Else
                itemText = "-"
            End If

            If result <> "" Then result = result & " / "
            result = result & itemText
        Else
            Exit For
        End If
    Next key

    If totalCount > maxItems Then
        result = result & " / +" & CStr(totalCount - maxItems)
    End If

    SCurveDiagnostics_BuildInlineWBSList = result

End Function
