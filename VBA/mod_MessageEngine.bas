Attribute VB_Name = "mod_MessageEngine"
Option Explicit

' Nom et mission : mod_MessageEngine prépare les collections de diagnostics destinées à l'historique et à la consultation.
' Responsabilité : ordonne les gravités, filtre les informations et avertissements acquittés, regroupe les arrêts et compose les compteurs de navigation.
' Entrées : collections de fiches de messages, état des acquittements, réglage d'affichage des informations et langue demandée.
' Sorties : collections ordonnées ou affichables, annotations d'acquittement et libellés de progression par gravité.
' Interactions : utilise les services d'acquittement et TextCatalog ; CoreBridge assure la journalisation et frmPlanningMessages présente les messages préparés.
' Limites : ne calcule pas les diagnostics et ne les persiste pas ; le regroupement des arrêts suppose leurs justificatifs d'historique et reste désactivé si le stockage est indisponible.


' Réordonne les messages en arrêts, avertissements puis informations en conservant l'ordre interne de chaque gravité ; les types inconnus ne sont pas repris.
Public Function MessageEngine_PrepareConsoleMessages(ByVal messages As Collection) As Collection

    Dim result As Collection
    Dim item As Variant

    Set result = New Collection

    If messages Is Nothing Then
        Set MessageEngine_PrepareConsoleMessages = result
        Exit Function
    End If

    For Each item In messages
        Select Case MessageEngine_NormalizeSeverity(CStr(item("Type")))
            Case "STOP"
                result.Add item
        End Select
    Next item

    For Each item In messages
        If MessageEngine_NormalizeSeverity(CStr(item("Type"))) = "WARNING" Then result.Add item
    Next item

    For Each item In messages
        If MessageEngine_NormalizeSeverity(CStr(item("Type"))) = "INFO" Then result.Add item
    Next item

    Set MessageEngine_PrepareConsoleMessages = result

End Function

' Sélectionne les messages affichables, y reporte l'état d'acquittement puis regroupe les arrêts multiples pour la consultation.
Public Function MessageEngine_PrepareDisplayMessages(ByVal messages As Collection) As Collection

    Dim included As Collection
    Dim item As Variant

    Set included = New Collection

    If messages Is Nothing Then
        Set MessageEngine_PrepareDisplayMessages = included
        Exit Function
    End If

    For Each item In messages
        If MessageEngine_ShouldIncludeInDisplay(item) Then
            MessageEngine_AnnotateAcknowledgement item
            included.Add item
        End If
    Next item

    Set MessageEngine_PrepareDisplayMessages = MessageEngine_GroupDisplayStops(included)

End Function

' Rassemble plusieurs arrêts en un message avec les justificatifs de leurs membres, mais conserve la collection telle quelle si un arrêt signale un stockage indisponible.
Private Function MessageEngine_GroupDisplayStops(ByVal messages As Collection) As Collection

    Dim result As Collection
    Dim item As Variant
    Dim consolidatedStop As Object
    Dim stopCount As Long
    Dim stopBlock As String
    Dim stopInserted As Boolean
    Dim severity As String
    Dim groupMembers As Collection
    Dim receipt As Object

    Set result = New Collection

    If messages Is Nothing Then
        Set MessageEngine_GroupDisplayStops = result
        Exit Function
    End If

    For Each item In messages
        If MessageEngine_NormalizeSeverity(CStr(item("Type"))) = "STOP" Then
            stopCount = stopCount + 1
            If item.Exists("HistoryState") Then
                If CStr(item("HistoryState")) = "STORE_UNAVAILABLE" Then
                    Set MessageEngine_GroupDisplayStops = messages
                    Exit Function
                End If
            End If
        End If
    Next item

    If stopCount <= 1 Then
        Set MessageEngine_GroupDisplayStops = messages
        Exit Function
    End If

    Set groupMembers = New Collection
    For Each item In messages
        severity = MessageEngine_NormalizeSeverity(CStr(item("Type")))

        If severity = "STOP" Then
            Set receipt = item("HistoryReceipt")
            groupMembers.Add CStr(receipt("Hash"))
            If stopBlock <> "" Then
                stopBlock = stopBlock & vbCrLf & vbCrLf & String$(36, "-") & vbCrLf & vbCrLf
            End If
            stopBlock = stopBlock & FormatPlanningConsoleMessageForCurrentLanguage(CStr(item("Message")))

            If Not stopInserted Then
                Set consolidatedStop = CreateObject("Scripting.Dictionary")
                consolidatedStop("Type") = "STOP"
                consolidatedStop("Message") = ""
                consolidatedStop("HistoryState") = "NOT_LOGGED"
                consolidatedStop("EventType") = "CONSOLE_STOP_GROUP"
                Set consolidatedStop("GroupMembers") = groupMembers
                consolidatedStop("Acknowledged") = False
                result.Add consolidatedStop
                stopInserted = True
            End If
        Else
            result.Add item
        End If
    Next item

    If Not consolidatedStop Is Nothing Then
        consolidatedStop("Message") = stopBlock
    End If

    Set MessageEngine_GroupDisplayStops = result

End Function

' Masque les informations selon le réglage et les avertissements déjà acquittés ; en cas de lecture impossible, conserve le message par prudence.
Private Function MessageEngine_ShouldIncludeInDisplay(ByVal item As Variant) As Boolean

    Dim severity As String

    On Error GoTo SafeExit

    severity = MessageEngine_NormalizeSeverity(CStr(item("Type")))

    If severity = "INFO" Then
        MessageEngine_ShouldIncludeInDisplay = ShouldShowInfoOnlyPlanningConsole()
        Exit Function
    End If

    If severity = "WARNING" Then
        MessageEngine_ShouldIncludeInDisplay = Not PlanningMessage_IsAcknowledged(item)
        Exit Function
    End If

    MessageEngine_ShouldIncludeInDisplay = True
    Exit Function

SafeExit:
    MessageEngine_ShouldIncludeInDisplay = True

End Function

' Actualise le champ d'acquittement des avertissements depuis le service commun et le fixe à faux pour les autres gravités.
Private Sub MessageEngine_AnnotateAcknowledgement(ByVal item As Variant)

    On Error GoTo SafeExit

    If MessageEngine_NormalizeSeverity(CStr(item("Type"))) <> "WARNING" Then
        item("Acknowledged") = False
        Exit Sub
    End If

    item("Acknowledged") = PlanningMessage_IsAcknowledged(item)

SafeExit:
End Sub

' Indique qu'une collection non vide mérite un affichage ; les politiques de suppression ou de report sont traitées ailleurs.
Public Function MessageEngine_ShouldShowConsole(ByVal messages As Collection) As Boolean

    If messages Is Nothing Then Exit Function
    If messages.Count = 0 Then Exit Function

    MessageEngine_ShouldShowConsole = True

End Function

' Compte les messages par gravité et situe la sélection dans sa catégorie pour composer le compteur localisé, avec indication des informations masquées.
Public Function MessageEngine_BuildCategoryProgressCaption( _
    ByVal messages As Collection, _
    ByVal currentIndex As Long, _
    ByVal currentType As String, _
    ByVal languageKey As String) As String

    Dim stopTotal As Long
    Dim warnTotal As Long
    Dim infoTotal As Long
    Dim stopIndex As Long
    Dim warnIndex As Long
    Dim infoIndex As Long
    Dim infoCaption As String
    Dim i As Long
    Dim item As Object
    Dim sev As String
    Dim normalizedCurrent As String

    If messages Is Nothing Then
        MessageEngine_BuildCategoryProgressCaption = TextCatalog_Get("CONSOLE.EMPTY.COUNTER", languageKey)
        Exit Function
    End If

    normalizedCurrent = MessageEngine_NormalizeSeverity(currentType)

    For i = 1 To messages.Count
        Set item = messages(i)
        sev = MessageEngine_NormalizeSeverity(CStr(item("Type")))

        Select Case sev
            Case "STOP"
                stopTotal = stopTotal + 1
                If i <= currentIndex Then stopIndex = stopIndex + 1
            Case "WARNING"
                warnTotal = warnTotal + 1
                If i <= currentIndex Then warnIndex = warnIndex + 1
            Case "INFO"
                infoTotal = infoTotal + 1
                If i <= currentIndex Then infoIndex = infoIndex + 1
        End Select
    Next i

    If normalizedCurrent <> "STOP" Then stopIndex = 0
    If normalizedCurrent <> "WARNING" Then warnIndex = 0
    If normalizedCurrent <> "INFO" Then infoIndex = 0

    If ShouldShowInfoOnlyPlanningConsole() Then
        infoCaption = TextCatalog_Format( _
            "CONSOLE.COUNTER.INFO_ACTIVE", _
            languageKey, _
            TextCatalog_Arguments("Index", CStr(infoIndex), "Total", CStr(infoTotal)))
    Else
        infoCaption = TextCatalog_Get("CONSOLE.COUNTER.INFO_MUTED", languageKey)
    End If

    MessageEngine_BuildCategoryProgressCaption = TextCatalog_Format( _
        "CONSOLE.COUNTER.ALL", _
        languageKey, _
        TextCatalog_Arguments( _
            "StopIndex", CStr(stopIndex), _
            "StopTotal", CStr(stopTotal), _
            "WarningIndex", CStr(warnIndex), _
            "WarningTotal", CStr(warnTotal), _
            "InfoCaption", infoCaption))

End Function

' Ramène ERROR à STOP et normalise casse et espaces des autres types pour les règles de préparation.
Private Function MessageEngine_NormalizeSeverity(ByVal msgType As String) As String

    Select Case UCase$(Trim$(msgType))
        Case "ERROR", "STOP"
            MessageEngine_NormalizeSeverity = "STOP"
        Case "WARNING"
            MessageEngine_NormalizeSeverity = "WARNING"
        Case "INFO"
            MessageEngine_NormalizeSeverity = "INFO"
        Case Else
            MessageEngine_NormalizeSeverity = UCase$(Trim$(msgType))
    End Select

End Function
