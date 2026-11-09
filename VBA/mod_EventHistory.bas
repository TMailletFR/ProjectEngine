Attribute VB_Name = "mod_EventHistory"
Option Explicit

' Nom et mission : mod_EventHistory conserve les événements du planning et prépare leur historique lisible.
' Responsabilité : gérer le journal CALC_ALARM, sa projection EVENT_HISTORY, les acquittements EVENT_ACK et leurs identités.
' Entrées : messages bilingues, gravité, contexte des tâches, reçus de persistance et réglages du domaine EVENT.
' Sorties : lignes journalisées, états d'acquittement, historique traduit et commandes de nettoyage.
' Interactions : les réglages fournissent langue et visibilité des informations ; le pont de calcul et le moteur de messages alimentent la console ; le workflow diffère les projections intermédiaires.
' Limites : ne calcule ni dates ni rendu Gantt ; un acquittement exige une identité explicite et ne doit pas être déduit du seul texte du message.



'===============================================================================
' DOMAINE / DOMAIN : Event History / ACK
'
' FR
' Possede le journal des evenements planning, les ACK et leur projection UI.
' Ne produit pas les diagnostics metier qu'il journalise.
'
' EN
' Owns planning event history, ACK state and their UI projection.
' Does not produce the business diagnostics it records.
'
' CONTRATS / CONTRACTS : BeginPlanningEventRun, EndPlanningEventRun, EventHistory_SetLanguage, EventHistory_ApplyLanguage, ShouldShowInfoOnlyPlanningConsole, EventHistory_SetShowInfo, EventHistory_CurrentShowInfo, Toggle_EventHistory_Info
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private Const CALC_ALARM_SHEET As String = "CALC_ALARM"
Private Const CALC_ALARM_TABLE As String = "tbl_CALC_ALARM"
Private Const EVENT_HISTORY_SHEET As String = "EVENT_HISTORY"
Private Const EVENT_HISTORY_TABLE As String = "tbl_EVENT_HISTORY"
Private Const EVENT_ACK_SHEET As String = "EVENT_ACK"
Private Const EVENT_ACK_TABLE As String = "tbl_EVENT_ACK"
Private Const EVENT_HISTORY_HEADER_ROW As Long = 3
Private Const EVENT_ACK_HEADER_ROW As Long = 2

Private Const EVENT_HISTORY_INFO_LABEL As String = "btn_EventHistory_Info_Label"
Private Const EVENT_HISTORY_INFO_BG As String = "btn_EventHistory_Info_BG"
Private Const EVENT_HISTORY_INFO_KNOB As String = "btn_EventHistory_Info_Knob"
Private Const EVENT_HISTORY_LANG_LABEL As String = "btn_EventHistory_Language_Label"
Private Const EVENT_HISTORY_LANG_BG As String = "btn_EventHistory_Language_BG"
Private Const EVENT_HISTORY_LANG_KNOB As String = "btn_EventHistory_Language_Knob"
Private Const EVENT_ACK_CLEAR_BUTTON As String = "btn_EventAck_ClearList"
Private mProjectionPending As Boolean
Private mProjectionHydrate As Boolean
Private mProjectionPropagate As Boolean
Private Const EVENT_HISTORY_CLEAR_BUTTON As String = "btn_EventHistory_ClearHistory"

Private gPlanningEventRunId As String
Private gPlanningEventRunActive As Boolean
Private gEventHistoryShowInfo As Boolean
Private gEventHistoryShowInfoInitialized As Boolean
Private gPlanningLanguage As String
Private gEventHistoryInternalWriteDepth As Long

' Ouvre un regroupement d'événements identifié par l'heure et la procédure d'origine pour rattacher les prochains messages à la même exécution.
Public Sub BeginPlanningEventRun(Optional ByVal sourceProcedure As String = "")

    gPlanningEventRunId = BuildPlanningEventRunId(sourceProcedure)
    gPlanningEventRunActive = True

End Sub

' Termine le regroupement courant et retire son identifiant afin qu'une exécution ultérieure en reçoive un nouveau.
Public Sub EndPlanningEventRun()

    gPlanningEventRunActive = False
    gPlanningEventRunId = vbNullString

End Sub

' Fixe la langue en mémoire pour les messages et l'historique ; tout code autre que FR ou EN revient au français.
Public Sub EventHistory_SetLanguage(ByVal languageCode As String)

    EnsureEventHistoryState

    Select Case UCase$(Trim$(languageCode))
        Case "EN"
            gPlanningLanguage = "EN"
        Case "FR"
            gPlanningLanguage = "FR"
        Case Else
            gPlanningLanguage = "FR"
    End Select

End Sub

' Applique éventuellement une nouvelle langue puis reprojette l'historique sans relire le réglage persistant ; les erreurs de projection remontent à l'appelant.
Public Sub EventHistory_ApplyLanguage(Optional ByVal languageCode As String = "")

    If Trim$(languageCode) <> "" Then EventHistory_SetLanguage languageCode
    Refresh_EventHistory_View False, True

End Sub

' Fournit la langue du domaine EVENT après initialisation des réglages encore absents de la mémoire.
Public Function EventHistory_CurrentLanguage() As String

    EnsureEventHistoryState
    EventHistory_CurrentLanguage = gPlanningLanguage

End Function

' Donne à la console la même langue que celle utilisée par l'historique des événements.
Private Function GetPlanningConsoleLanguage() As String

    GetPlanningConsoleLanguage = EventHistory_CurrentLanguage()

End Function

' Expose le réglage qui autorise les messages d'information dans la console, en le chargeant des options au premier accès.
Public Function ShouldShowInfoOnlyPlanningConsole() As Boolean

    EnsureEventHistoryState
    ShouldShowInfoOnlyPlanningConsole = gEventHistoryShowInfo

End Function

' Actualise en mémoire l'autorisation d'afficher les informations, sans enregistrer elle-même une option ni refaire la vue.
Public Sub EventHistory_SetShowInfo(ByVal showInfo As Boolean)

    EnsureEventHistoryState
    gEventHistoryShowInfo = showInfo

End Sub

' Renvoie l'autorisation courante d'afficher les messages d'information en passant par son accès initialisé.
Public Function EventHistory_CurrentShowInfo() As Boolean

    EventHistory_CurrentShowInfo = ShouldShowInfoOnlyPlanningConsole()

End Function

' Confie aux options le changement de visibilité des informations, pour conserver leur circuit normal de mise à jour.
Public Sub Toggle_EventHistory_Info()
    Settings_ToggleInfoMessages

End Sub

' Demande aux options de basculer la langue du domaine EVENT plutôt que de modifier directement l'affichage.
Public Sub Toggle_EventHistory_Language()
    Settings_ToggleEventHistoryLanguage

End Sub

' Accepte les modifications manuelles reconnues dans la table d'acquittement, les normalise et actualise l'historique ; les autres changements sont annulés. Ignore les écritures internes et ne réactive pas les événements si un arrêt de macro est demandé.
Public Sub Handle_EventHistory_Change(ByVal ws As Worksheet, ByVal Target As Range)

    On Error GoTo SafeExit

    If IsPlanningEventInternalWriteActive() Then Exit Sub

    If Not ws Is Nothing Then
        If CStr(ws.Name) = EVENT_ACK_SHEET Then
            If IsAllowedManualEventAckChange(ws, Target) Then
                Application.EnableEvents = False
                NormalizeManualEventAckRows ws, Target
                Refresh_EventHistory_View
                GoTo SafeExit
            End If
        End If
    End If

    Application.EnableEvents = False
    Application.Undo

SafeExit:
    If Not IsMacroAbortRequested() Then
        Application.EnableEvents = True
    End If

End Sub

' Reconnaît une sélection touchant les données d'acquittement, ou leur première ligne d'insertion si la table est vide, à condition de ne pas toucher l'en-tête.
Private Function IsAllowedManualEventAckChange(ByVal ws As Worksheet, ByVal Target As Range) As Boolean

    Dim tblAck As ListObject
    Dim editableRange As Range

    If ws Is Nothing Then Exit Function
    If Target Is Nothing Then Exit Function

    On Error Resume Next
    Set tblAck = ws.ListObjects(EVENT_ACK_TABLE)
    On Error GoTo 0

    If tblAck Is Nothing Then Exit Function
    If Intersect(Target, tblAck.HeaderRowRange) Is Nothing Then
        If Not tblAck.DataBodyRange Is Nothing Then
            Set editableRange = tblAck.DataBodyRange
        Else
            Set editableRange = tblAck.Range.Offset(1, 0).Resize(1, tblAck.Range.Columns.Count)
        End If

        IsAllowedManualEventAckChange = Not Intersect(Target, editableRange) Is Nothing
    End If

End Function

' Sur les lignes d'acquittement touchées, remplace un état vide par vrai et met la gravité en majuscules avant de reconstruire la vue.
Private Sub NormalizeManualEventAckRows(ByVal ws As Worksheet, ByVal Target As Range)

    Dim tblAck As ListObject
    Dim touched As Range
    Dim rowRange As Range
    Dim acknowledgedCell As Range
    Dim severityCell As Range

    If ws Is Nothing Then Exit Sub
    If Target Is Nothing Then Exit Sub

    On Error Resume Next
    Set tblAck = ws.ListObjects(EVENT_ACK_TABLE)
    On Error GoTo 0

    If tblAck Is Nothing Then Exit Sub
    If tblAck.DataBodyRange Is Nothing Then Exit Sub

    Set touched = Intersect(Target, tblAck.DataBodyRange)
    If touched Is Nothing Then Exit Sub

    For Each rowRange In touched.rows
        Set acknowledgedCell = Intersect(rowRange.EntireRow, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED).DataBodyRange)
        If Not acknowledgedCell Is Nothing Then
            If Trim$(CStr(acknowledgedCell.Cells(1, 1).value)) = "" Then acknowledgedCell.Cells(1, 1).value = True
        End If

        Set severityCell = Intersect(rowRange.EntireRow, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY).DataBodyRange)
        If Not severityCell Is Nothing Then
            If Trim$(CStr(severityCell.Cells(1, 1).value)) <> "" Then severityCell.Cells(1, 1).value = UCase$(Trim$(CStr(severityCell.Cells(1, 1).value)))
        End If
    Next rowRange

End Sub

' Reconstruit en bloc l'historique du plus récent au plus ancien avec les textes de la langue choisie et les acquittements correspondants. Pendant un workflow non final, mémorise la demande pour éviter les projections intermédiaires.
Public Sub Refresh_EventHistory_View( _
    Optional ByVal hydratePersistedLanguage As Boolean = True, _
    Optional ByVal propagateErrors As Boolean = False)

    If IsPlanningWorkflowActive() And Not IsPlanningWorkflowFinalDisplay() Then
        mProjectionPending = True
        mProjectionHydrate = mProjectionHydrate Or hydratePersistedLanguage
        mProjectionPropagate = mProjectionPropagate Or propagateErrors
        Profiler_RecordCounter "EventHistoryDeferredRequests", 1
        Exit Sub
    End If
    hydratePersistedLanguage = hydratePersistedLanguage Or mProjectionHydrate
    propagateErrors = propagateErrors Or mProjectionPropagate
    mProjectionPending = False: mProjectionHydrate = False: mProjectionPropagate = False

    Dim perfScope As clsPerfScope

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAlarm As ListObject
    Dim tblHistory As ListObject
    Dim tblAck As ListObject
    Dim ackLookup As Object

    Dim r As Long
    Dim newRow As ListRow
    Dim msgText As String
    Dim severity As String
    Dim eventType As String
    Dim eventHash As String
    Dim internalWriteStarted As Boolean
    Dim oldScreenUpdating As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    Set perfScope = Profiler_BeginScope("Refresh_EventHistory_View", "Event History")
    If hydratePersistedLanguage Then _
        EventHistory_SetLanguage Settings_GetOwnerLanguage("EVENT")

    oldScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo CleanFail
    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    Set tblAlarm = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    Set tblHistory = wsHistory.ListObjects(EVENT_HISTORY_TABLE)
    Set tblAck = wsAck.ListObjects(EVENT_ACK_TABLE)
    Set ackLookup = BuildEventAckLookup(tblAck)

    If tblAlarm.DataBodyRange Is Nothing Then
        ClearPlanningEventTableRows tblHistory
    Else
        Dim alarmValues As Variant, historyValues() As Variant, count As Long, dest As Long
        Dim dateCol As Long, timeCol As Long, severityCol As Long, typeCol As Long, hashCol As Long
        Dim frCol As Long, enCol As Long, frDetailsCol As Long, enDetailsCol As Long
        Dim outDate As Long, outHour As Long, outSeverity As Long, outMessage As Long, outAck As Long
        count = tblAlarm.ListRows.Count
        alarmValues = tblAlarm.DataBodyRange.Value2
        dateCol = tblAlarm.ListColumns("Date").Index: timeCol = tblAlarm.ListColumns("Time").Index
        severityCol = tblAlarm.ListColumns("Severity").Index
        typeCol = tblAlarm.ListColumns("Event Type").Index: hashCol = tblAlarm.ListColumns("Hash").Index
        frCol = tblAlarm.ListColumns("FR Message").Index: enCol = tblAlarm.ListColumns("EN Message").Index
        frDetailsCol = tblAlarm.ListColumns("FR Details").Index: enDetailsCol = tblAlarm.ListColumns("EN Details").Index
        outDate = SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_DATE).Index
        outHour = SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_HOUR).Index
        outSeverity = SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_SEVERITY).Index
        outMessage = SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_MESSAGE).Index
        outAck = SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_ACKNOWLEDGED).Index
        ReDim historyValues(1 To count, 1 To tblHistory.ListColumns.Count)
        For r = count To 1 Step -1
            dest = count - r + 1
            severity = UCase$(Trim$(CStr(alarmValues(r, severityCol))))
            eventType = Trim$(CStr(alarmValues(r, typeCol)))
            eventHash = Trim$(CStr(alarmValues(r, hashCol)))
            msgText = BuildEventHistoryDisplayMessage(CStr(alarmValues(r, frCol)), CStr(alarmValues(r, enCol)), _
                CStr(alarmValues(r, frDetailsCol)), CStr(alarmValues(r, enDetailsCol)))
            historyValues(dest, outDate) = alarmValues(r, dateCol)
            historyValues(dest, outHour) = alarmValues(r, timeCol)
            historyValues(dest, outSeverity) = "'" & severity
            historyValues(dest, outMessage) = "'" & msgText
            historyValues(dest, outAck) = IsEventAcknowledged(ackLookup, severity, eventType, eventHash)
        Next r
        ClearPlanningEventTableRows tblHistory
        tblHistory.Resize tblHistory.HeaderRowRange.Resize(count + 1, tblHistory.ListColumns.Count)
        tblHistory.HeaderRowRange.Offset(1, 0).Resize(count, tblHistory.ListColumns.Count).Formula = historyValues
        Profiler_RecordCounter "EventHistoryBulkRows", count
        Profiler_RecordOperation "EventHistoryBulkWrites", 1, 0#
    End If

    ApplyPlanningEventFormats tblAlarm, tblHistory, tblAck
    EnsureEventHistoryToggleShapes wsHistory
    RefreshEventHistoryToggleVisuals wsHistory

CleanExit:
    If internalWriteStarted Then
        EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    End If
    Application.ScreenUpdating = oldScreenUpdating
    If errorNumber <> 0 And propagateErrors Then
        On Error GoTo 0
        Err.Raise errorNumber, errorSource, errorDescription
    End If
    Exit Sub

CleanFail:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Resume CleanExit

End Sub


' Exécute la projection d'historique restée en attente avec les options de langue et de remontée d'erreurs accumulées.
Public Sub EventHistory_FlushPendingProjection()
    If mProjectionPending Then Refresh_EventHistory_View mProjectionHydrate, mProjectionPropagate
End Sub

' Extrait la partie française ou anglaise d'un message balisé FR/EN ; laisse inchangé un texte dont cette structure n'est pas reconnue.
Public Function FormatPlanningConsoleMessageForCurrentLanguage(ByVal rawMessage As String) As String

    Dim txt As String
    Dim upperTxt As String
    Dim enPos As Long
    Dim enMarkerLen As Long
    Dim frPart As String
    Dim enPart As String

    EnsureEventHistoryState

    txt = TrimPlanningMessageLineEdges(CStr(rawMessage))
    upperTxt = UCase$(txt)

    If Left$(upperTxt, 3) <> "FR:" Then
        FormatPlanningConsoleMessageForCurrentLanguage = TrimPlanningMessageLineEdges(txt)
        Exit Function
    End If

    enPos = InStr(1, upperTxt, vbCrLf & "EN:", vbTextCompare)
    enMarkerLen = Len(vbCrLf & "EN:")
    If enPos = 0 Then
        enPos = InStr(1, upperTxt, vbLf & "EN:", vbTextCompare)
        enMarkerLen = Len(vbLf & "EN:")
    End If
    If enPos = 0 Then
        FormatPlanningConsoleMessageForCurrentLanguage = TrimPlanningMessageLineEdges(txt)
        Exit Function
    End If

    frPart = Mid$(txt, 4, enPos - 4)
    enPart = Mid$(txt, enPos + enMarkerLen)

    If UCase$(Trim$(gPlanningLanguage)) = "EN" Then
        FormatPlanningConsoleMessageForCurrentLanguage = TrimPlanningMessageLineEdges(enPart)
    Else
        FormatPlanningConsoleMessageForCurrentLanguage = TrimPlanningMessageLineEdges(frPart)
    End If

End Function

' Associe le type d'événement et son empreinte dans un jeton d'acquittement ; refuse une identité incomplète.
Public Function BuildPlanningWarningAckToken( _
    ByVal eventType As String, _
    ByVal eventHash As String) As String

    If Trim$(eventType) = "" Then Exit Function
    If Trim$(eventHash) = "" Then Exit Function

    BuildPlanningWarningAckToken = UCase$(Trim$(eventType)) & "|" & Trim$(eventHash)

End Function

' Vérifie que tous les jetons d'un message acquittable figurent dans la table d'acquittement. Peut préparer l'infrastructure manquante, mais ne recherche pas d'équivalence par le texte.
Public Function PlanningMessage_IsAcknowledged(ByVal item As Variant, Optional ByVal ensureInfrastructure As Boolean = True) As Boolean

    Dim msgType As String
    Dim ackTokens As String
    Dim tblAck As ListObject
    Dim ackLookup As Object

    On Error GoTo SafeExit

    msgType = NormalizeConsoleEventSeverity(CStr(item("Type")))
    If Not PlanningMessage_SupportsAcknowledgement(item) Then Exit Function

    On Error Resume Next
    Set tblAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET).ListObjects(EVENT_ACK_TABLE)
    On Error GoTo SafeExit
    If tblAck Is Nothing Then
        If Not ensureInfrastructure Then Exit Function
        EnsurePlanningEventHistoryInfrastructure
        Set tblAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET).ListObjects(EVENT_ACK_TABLE)
    End If

    Set ackLookup = BuildEventAckLookup(tblAck)

    ackTokens = PlanningMessage_BuildAckTokens(item)
    If Trim$(ackTokens) <> "" Then
        PlanningMessage_IsAcknowledged = ArePlanningWarningAckTokensAcknowledged(ackLookup, ackTokens, msgType)
        Exit Function
    End If

SafeExit:
End Function

' N'autorise l'acquittement que pour un message admissible portant au moins un jeton d'identité exploitable.
Public Function PlanningMessage_CanAcknowledge(ByVal item As Variant) As Boolean

    On Error GoTo SafeExit

    If Not PlanningMessage_SupportsAcknowledgement(item) Then Exit Function
    PlanningMessage_CanAcknowledge = (Trim$(PlanningMessage_BuildAckTokens(item)) <> "")

SafeExit:
End Function


' Réserve l'acquittement aux avertissements et aux informations explicitement marquées comme devant être acquittées.
Private Function PlanningMessage_SupportsAcknowledgement(ByVal item As Variant) As Boolean
    Dim severity As String
    On Error GoTo NotSupported
    severity = NormalizeConsoleEventSeverity(CStr(item("Type")))
    If severity = "WARNING" Then
        PlanningMessage_SupportsAcknowledgement = True
    ElseIf severity = "INFO" Then
        If item.Exists("AcknowledgementRequired") Then
            PlanningMessage_SupportsAcknowledgement = CBool(item("AcknowledgementRequired"))
        End If
    End If
NotSupported:
End Function

' Ajoute ou retire les acquittements d'un message puis actualise son état et l'historique. Sauvegarde les lignes précédentes pour tenter leur restauration si l'opération échoue.
Public Sub SetPlanningWarningAckState( _
    ByVal item As Variant, _
    ByVal acknowledged As Boolean, _
    Optional ByVal propagateErrors As Boolean = False)

    Dim ackTokens As String
    Dim tokens() As String
    Dim oneToken As Variant
    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim internalWriteStarted As Boolean
    Dim tblAck As ListObject, previousValues As Variant, previousCount As Long
    Dim snapshotTaken As Boolean

    Dim errorNumber As Long, errorSource As String, errorDescription As String

    On Error GoTo Failed

    If Not PlanningMessage_CanAcknowledge(item) Then Exit Sub

    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    Set tblAck = wsAck.ListObjects(EVENT_ACK_TABLE)
    previousCount = tblAck.ListRows.Count
    If Not tblAck.DataBodyRange Is Nothing Then previousValues = tblAck.DataBodyRange.Formula
    snapshotTaken = True

    ackTokens = PlanningMessage_BuildAckTokens(item)
    tokens = Split(ackTokens, ";")

    For Each oneToken In tokens
        If Trim$(CStr(oneToken)) <> "" Then
            If acknowledged Then
                UpsertPlanningWarningAckToken CStr(oneToken), item
            Else
                RemovePlanningWarningAckToken CStr(oneToken), NormalizeConsoleEventSeverity(CStr(item("Type")))
            End If
        End If
    Next oneToken

    item("Acknowledged") = PlanningMessage_IsAcknowledged(item)
    Refresh_EventHistory_View True, True

SafeExit:
    If errorNumber <> 0 And snapshotTaken Then
        On Error Resume Next
        RestorePlanningAckRows tblAck, previousValues, previousCount
        If Err.Number = 0 Then
            item("Acknowledged") = PlanningMessage_IsAcknowledged(item, False)
            Refresh_EventHistory_View True, True
        End If
        If Err.Number <> 0 Then errorDescription = errorDescription & vbCrLf & "ROLLBACK: " & Err.Description
        On Error GoTo 0
    End If
    If internalWriteStarted Then
        EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    End If
    If errorNumber <> 0 And propagateErrors Then
        Err.Raise errorNumber, errorSource, errorDescription
    End If
    If errorNumber <> 0 Then CalcBridge_ShowSingleConsoleMessage "STOP", "COMMON.ERROR.PROCEDURE_INLINE", _
        TextCatalog_Arguments("Procedure", "SetPlanningWarningAckState", "Details", errorDescription)
    Exit Sub
Failed:
    errorNumber = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
    Resume SafeExit
End Sub


' Rétablit les formules et le nombre exact de lignes d'acquittement sauvegardées, puis relit leur contenu pour contrôler la restauration.
Private Sub RestorePlanningAckRows(ByVal tbl As ListObject, ByRef previousValues As Variant, ByVal previousCount As Long)
    Dim actual As Variant, r As Long, c As Long
    ClearPlanningEventTableRows tbl
    If previousCount > 0 Then
        tbl.Resize tbl.HeaderRowRange.Resize(previousCount + 1, tbl.ListColumns.Count)
        If tbl.DataBodyRange Is Nothing Then tbl.ListRows.Add
        If tbl.ListRows.Count <> previousCount Then Err.Raise 5, , "ACK_RESTORE_ROW_COUNT"
        tbl.DataBodyRange.Formula = previousValues
        actual = tbl.DataBodyRange.Formula
        For r = 1 To previousCount
            For c = 1 To tbl.ListColumns.Count
                If Not DataSync_ValuesEqual(actual(r, c), previousValues(r, c)) Then Err.Raise 5, , "ACK_RESTORE_CONTENT"
            Next c
        Next r
    ElseIf tbl.ListRows.Count <> 0 Then
        Err.Raise 5, , "ACK_RESTORE_EMPTY_FAILED"
    End If
End Sub

' Efface les acquittements après autorisation du schéma du classeur, puis reprojette l'historique sans supprimer ses événements.
Public Sub ClearPlanningWarningAcknowledgements()
    If Not WorkbookSchema_UserActionAllowed() Then Exit Sub

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAck As ListObject
    Dim internalWriteStarted As Boolean

    On Error GoTo CleanFail
    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    Set tblAck = wsAck.ListObjects(EVENT_ACK_TABLE)

    ClearPlanningEventTableRows tblAck

    Refresh_EventHistory_View

CleanExit:
    If internalWriteStarted Then
        EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    End If
    Exit Sub

CleanFail:
    Resume CleanExit

End Sub

' Vide le journal source et sa vue après autorisation de l'action utilisateur ; conserve la liste des acquittements.
Public Sub ClearPlanningEventHistory()
    If Not WorkbookSchema_UserActionAllowed() Then Exit Sub

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAlarm As ListObject
    Dim tblHistory As ListObject
    Dim internalWriteStarted As Boolean

    On Error GoTo CleanFail
    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    Set tblAlarm = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    Set tblHistory = wsHistory.ListObjects(EVENT_HISTORY_TABLE)

    ClearPlanningEventTableRows tblAlarm
    ClearPlanningEventTableRows tblHistory

    Refresh_EventHistory_View

CleanExit:
    If internalWriteStarted Then
        EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    End If
    Exit Sub

CleanFail:
    Resume CleanExit

End Sub

' Prend les jetons explicites d'un message, ou les forme depuis son type et son empreinte. Un message sans ces métadonnées reste sans acquittement, même s'il a déjà été journalisé.
Private Function PlanningMessage_BuildAckTokens(ByVal item As Variant) As String

    Dim eventType As String
    Dim eventHash As String

    On Error GoTo SafeExit

    If Not PlanningMessage_SupportsAcknowledgement(item) Then Exit Function
    PlanningMessage_BuildAckTokens = PlanningMessage_GetOptionalText(item, "AckTokens")
    If Trim$(PlanningMessage_BuildAckTokens) <> "" Then Exit Function

    eventType = PlanningMessage_GetOptionalText(item, "EventType")
    eventHash = PlanningMessage_GetOptionalText(item, "Hash")

    'Explicit semantic metadata remains ACK-able even when history was logged by
    'the producer. Warnings without metadata intentionally have no text fallback.
    If eventType = "" Or eventHash = "" Then Exit Function

    PlanningMessage_BuildAckTokens = BuildPlanningWarningAckToken(eventType, eventHash)

SafeExit:
End Function

' Construit une identité SHA-256 à partir de la gravité, du type, du périmètre, du sujet et des arguments métier canonisés, indépendamment des traductions affichées.
Public Function BuildPlanningEventIdentityV2( _
    ByVal severity As String, _
    ByVal eventType As String, _
    ByVal scopeKind As String, _
    ByVal subjectId As String, _
    Optional ByVal semanticArguments As Object = Nothing) As String

    Dim payload As String

    If Trim$(severity) = "" Then Exit Function
    If Trim$(eventType) = "" Then Exit Function
    If Trim$(scopeKind) = "" Then Exit Function

    payload = PlanningEventIdentity_Field("Version", "EVI2") & _
        PlanningEventIdentity_Field("Severity", UCase$(Trim$(severity))) & _
        PlanningEventIdentity_Field("EventType", UCase$(Trim$(eventType))) & _
        PlanningEventIdentity_Field("Scope", UCase$(Trim$(scopeKind))) & _
        PlanningEventIdentity_Field("Subject", Trim$(subjectId)) & _
        PlanningEventIdentity_CanonicalArguments(semanticArguments)

    BuildPlanningEventIdentityV2 = "EVI2:" & DeterministicDigest_SHA256Hex(payload)

End Function

' Ordonne les clés des arguments et encode leurs valeurs avec leurs types pour stabiliser l'identité d'un événement.
Private Function PlanningEventIdentity_CanonicalArguments(ByVal arguments As Object) As String

    Dim keys As Variant
    Dim i As Long
    Dim key As String
    Dim objectValue As Object
    Dim canonicalValue As String

    If arguments Is Nothing Then
        PlanningEventIdentity_CanonicalArguments = PlanningEventIdentity_Field("Arguments", "")
        Exit Function
    End If

    If arguments.Count = 0 Then
        PlanningEventIdentity_CanonicalArguments = PlanningEventIdentity_Field("Arguments", "")
        Exit Function
    End If

    keys = arguments.Keys
    PlanningEventIdentity_SortStrings keys

    For i = LBound(keys) To UBound(keys)
        key = CStr(keys(i))
        If IsObject(arguments(key)) Then
            Set objectValue = arguments(key)
            canonicalValue = PlanningEventIdentity_CanonicalObject(objectValue)
        Else
            canonicalValue = PlanningEventIdentity_CanonicalValue(arguments(key))
        End If
        PlanningEventIdentity_CanonicalArguments = PlanningEventIdentity_CanonicalArguments & _
            PlanningEventIdentity_Field(UCase$(Trim$(key)), canonicalValue)
    Next i

End Function


' Distingue dans l'identité les textes, nombres, dates, booléens et valeurs absentes ; rejette les valeurs d'erreur plutôt que de les assimiler à du texte.
Private Function PlanningEventIdentity_CanonicalValue(ByVal value As Variant) As String

    If IsObject(value) Then
        PlanningEventIdentity_CanonicalValue = PlanningEventIdentity_CanonicalObject(value)
    ElseIf IsArray(value) Then
        PlanningEventIdentity_CanonicalValue = PlanningEventIdentity_CanonicalArray(value)
    ElseIf IsNull(value) Then
        PlanningEventIdentity_CanonicalValue = "Z:"
    ElseIf IsEmpty(value) Then
        PlanningEventIdentity_CanonicalValue = "E:"
    ElseIf IsError(value) Then
        Err.Raise 5, "BuildPlanningEventIdentityV2", _
            "Error values are not supported in semantic event identity arguments."
    ElseIf VarType(value) = vbBoolean Then
        PlanningEventIdentity_CanonicalValue = "B:" & IIf(CBool(value), "1", "0")
    ElseIf VarType(value) = vbDate Then
        PlanningEventIdentity_CanonicalValue = "D:" & PlanningEventIdentity_InvariantNumber(CDbl(CDate(value)))
    ElseIf VarType(value) = vbString Then
        PlanningEventIdentity_CanonicalValue = "S:" & CStr(value)
    ElseIf IsNumeric(value) Then
        PlanningEventIdentity_CanonicalValue = "N:" & PlanningEventIdentity_InvariantNumber(CDbl(value))
    Else
        PlanningEventIdentity_CanonicalValue = "S:" & CStr(value)
    End If

End Function


' Encode les dictionnaires par clés triées et les collections par éléments canonisés triés, afin que leur ordre d'insertion ne change pas l'identité. Rejette les autres types d'objets.
Private Function PlanningEventIdentity_CanonicalObject(ByVal value As Object) As String

    Dim keys As Variant
    Dim items() As String
    Dim i As Long
    Dim key As String
    Dim item As Variant
    Dim objectValue As Object
    Dim canonicalValue As String

    Select Case TypeName(value)
        Case "Dictionary", "Scripting.Dictionary"
            If value.Count = 0 Then
                PlanningEventIdentity_CanonicalObject = "M:0:"
                Exit Function
            End If

            keys = value.Keys
            PlanningEventIdentity_SortStrings keys
            For i = LBound(keys) To UBound(keys)
                key = CStr(keys(i))
                If IsObject(value(key)) Then
                    Set objectValue = value(key)
                    canonicalValue = PlanningEventIdentity_CanonicalObject(objectValue)
                Else
                    canonicalValue = PlanningEventIdentity_CanonicalValue(value(key))
                End If
                PlanningEventIdentity_CanonicalObject = PlanningEventIdentity_CanonicalObject & _
                    PlanningEventIdentity_Field(UCase$(Trim$(key)), canonicalValue)
            Next i
            PlanningEventIdentity_CanonicalObject = "M:" & CStr(value.Count) & ":" & _
                PlanningEventIdentity_CanonicalObject

        Case "Collection"
            If value.Count = 0 Then
                PlanningEventIdentity_CanonicalObject = "C:0:"
                Exit Function
            End If

            ReDim items(0 To value.Count - 1)
            i = 0
            For Each item In value
                If IsObject(item) Then
                    Set objectValue = item
                    items(i) = PlanningEventIdentity_CanonicalObject(objectValue)
                Else
                    items(i) = PlanningEventIdentity_CanonicalValue(item)
                End If
                i = i + 1
            Next item
            PlanningEventIdentity_SortStrings items
            For i = LBound(items) To UBound(items)
                PlanningEventIdentity_CanonicalObject = PlanningEventIdentity_CanonicalObject & _
                    PlanningEventIdentity_Field("Item", items(i))
            Next i
            PlanningEventIdentity_CanonicalObject = "C:" & CStr(value.Count) & ":" & _
                PlanningEventIdentity_CanonicalObject

        Case Else
            Err.Raise 5, "BuildPlanningEventIdentityV2", _
                "Unsupported semantic event identity object type: " & TypeName(value)
    End Select

End Function


' Encode un tableau à une dimension en conservant l'ordre de ses éléments ; signale les tableaux qui ne respectent pas ce contrat.
Private Function PlanningEventIdentity_CanonicalArray(ByVal value As Variant) As String

    Dim i As Long
    Dim count As Long

    On Error GoTo UnsupportedArray
    count = UBound(value) - LBound(value) + 1
    For i = LBound(value) To UBound(value)
        PlanningEventIdentity_CanonicalArray = PlanningEventIdentity_CanonicalArray & _
            PlanningEventIdentity_Field("Item", PlanningEventIdentity_CanonicalValue(value(i)))
    Next i
    PlanningEventIdentity_CanonicalArray = "A:" & CStr(count) & ":" & _
        PlanningEventIdentity_CanonicalArray
    Exit Function

UnsupportedArray:
    Err.Raise 5, "BuildPlanningEventIdentityV2", _
        "Only one-dimensional arrays are supported in semantic event identity arguments."

End Function


' Écrit un nombre avec une représentation indépendante du séparateur décimal régional pour stabiliser les empreintes.
Private Function PlanningEventIdentity_InvariantNumber(ByVal value As Double) As String

    PlanningEventIdentity_InvariantNumber = Trim$(Str$(value))

End Function


' Préfixe le nom et la valeur d'un champ par leurs longueurs pour éviter les ambiguïtés lors de la concaténation d'une identité.
Private Function PlanningEventIdentity_Field(ByVal fieldName As String, ByVal fieldValue As String) As String

    PlanningEventIdentity_Field = CStr(Len(fieldName)) & ":" & fieldName & _
        CStr(Len(fieldValue)) & ":" & fieldValue

End Function


' Impose un ordre binaire aux chaînes utilisées dans les identités, sans dépendre des règles locales de tri.
Private Sub PlanningEventIdentity_SortStrings(ByRef values As Variant)

    Dim i As Long
    Dim j As Long
    Dim tmp As Variant

    For i = LBound(values) To UBound(values) - 1
        For j = i + 1 To UBound(values)
            If StrComp(CStr(values(i)), CStr(values(j)), vbBinaryCompare) > 0 Then
                tmp = values(i)
                values(i) = values(j)
                values(j) = tmp
            End If
        Next j
    Next i

End Sub

' Prépare les trois feuilles et tables d'événements, leurs formats et leurs commandes sous un garde d'écriture interne ; remet ce garde à son niveau précédent en sortie.
Public Sub EnsurePlanningEventHistoryInfrastructure()

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAlarm As ListObject
    Dim tblHistory As ListObject
    Dim tblAck As ListObject
    Dim internalWriteStarted As Boolean

    On Error GoTo CleanFail
    gEventHistoryInternalWriteDepth = gEventHistoryInternalWriteDepth + 1
    internalWriteStarted = True

    Set wsAlarm = EnsurePlanningEventSheet(CALC_ALARM_SHEET)
    Set wsHistory = EnsurePlanningEventSheet(EVENT_HISTORY_SHEET)
    Set wsAck = EnsurePlanningEventSheet(EVENT_ACK_SHEET)

    EnsurePlanningEventTable wsAlarm, CALC_ALARM_TABLE, CalcAlarmHeaders()
    EnsurePlanningEventTable wsHistory, EVENT_HISTORY_TABLE, EventHistoryHeaders(), EVENT_HISTORY_HEADER_ROW
    EnsurePlanningEventTable wsAck, EVENT_ACK_TABLE, EventAckHeaders(), EVENT_ACK_HEADER_ROW

    Set tblAlarm = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    Set tblHistory = wsHistory.ListObjects(EVENT_HISTORY_TABLE)
    Set tblAck = wsAck.ListObjects(EVENT_ACK_TABLE)
    ApplyPlanningEventFormats tblAlarm, tblHistory, tblAck
    EnsureEventHistoryToggleShapes wsHistory
    EnsureEventHistoryCommandButtons wsHistory, wsAck
    RefreshEventHistoryToggleVisuals wsHistory

CleanExit:
    If internalWriteStarted Then
        gEventHistoryInternalWriteDepth = gEventHistoryInternalWriteDepth - 1
        If gEventHistoryInternalWriteDepth < 0 Then gEventHistoryInternalWriteDepth = 0
    End If
    Exit Sub

CleanFail:
    Resume CleanExit

End Sub

' Ajoute au journal une ligne bilingue horodatée et renvoie un reçu avec son identité, après projection éventuelle. En cas d'échec, tente de supprimer uniquement la dernière ligne qu'elle vient de créer.
Public Function LogPlanningEvent( _
    ByVal severity As String, _
    ByVal eventType As String, _
    ByVal eventHash As String, _
    ByVal frMessage As String, _
    ByVal enMessage As String, _
    ByVal frDetails As String, _
    ByVal enDetails As String, _
    ByVal sourceProcedure As String, _
    Optional ByVal sourceSheet As String = "", _
    Optional ByVal sourceTable As String = "", _
    Optional ByVal taskId As String = "", _
    Optional ByVal wbsValue As String = "", _
    Optional ByVal taskName As String = "", _
    Optional ByVal refreshView As Boolean = True) As Object

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAlarm As ListObject
    Dim tblHistory As ListObject
    Dim alarmRow As ListRow
    Dim eventTs As Date
    Dim finalHash As String
    Dim normalizedWbs As String
    Dim internalWriteStarted As Boolean
    Dim eventId As String
    Dim receipt As Object
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String
    Dim eventValues() As Variant
    Dim ownedRowIndex As Long

    On Error GoTo CleanFail
    If Trim$(severity) = "" Then Err.Raise 5, "LogPlanningEvent", "Severity is required."
    If Trim$(eventType) = "" Then Err.Raise 5, "LogPlanningEvent", "Event type is required."

    EnsurePlanningEventRunId sourceProcedure
    frMessage = TrimPlanningMessageLineEdges(frMessage)
    enMessage = TrimPlanningMessageLineEdges(enMessage)
    frDetails = TrimPlanningMessageLineEdges(frDetails)
    enDetails = TrimPlanningMessageLineEdges(enDetails)
    normalizedWbs = NormalizeWBS(wbsValue)

    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    Set tblAlarm = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    Set tblHistory = wsHistory.ListObjects(EVENT_HISTORY_TABLE)

    eventTs = Now
    finalHash = Trim$(eventHash)
    If finalHash = "" Then
        finalHash = BuildPlanningEventHash( _
            severity, eventType, frMessage, enMessage, frDetails, enDetails, _
            sourceProcedure, sourceSheet, sourceTable, taskId, normalizedWbs, taskName)
    End If

    ownedRowIndex = tblAlarm.ListRows.Count + 1
    Set alarmRow = tblAlarm.ListRows.Add
    eventId = BuildPlanningEventId(tblAlarm.ListRows.Count, eventTs)
    ReDim eventValues(1 To 1, 1 To 19)
    eventValues(1, 1) = eventId
    eventValues(1, 2) = gPlanningEventRunId
    eventValues(1, 3) = CDbl(eventTs)
    eventValues(1, 4) = CDbl(DateValue(eventTs))
    eventValues(1, 5) = CDbl(TimeValue(eventTs))
    eventValues(1, 6) = UCase$(Trim$(severity))
    eventValues(1, 7) = Trim$(eventType)
    eventValues(1, 8) = finalHash
    eventValues(1, 9) = False
    eventValues(1, 10) = Trim$(sourceSheet)
    eventValues(1, 11) = Trim$(sourceTable)
    eventValues(1, 12) = Trim$(taskId)
    eventValues(1, 13) = normalizedWbs
    eventValues(1, 14) = Trim$(taskName)
    eventValues(1, 15) = frMessage
    eventValues(1, 16) = enMessage
    eventValues(1, 17) = frDetails
    eventValues(1, 18) = enDetails
    eventValues(1, 19) = Trim$(sourceProcedure)
    alarmRow.Range.Cells(1, 13).NumberFormat = "@"
    alarmRow.Range.Value2 = eventValues

    If refreshView Then
        Refresh_EventHistory_View True, True
    End If
    Set receipt = CreateObject("Scripting.Dictionary")
    receipt("EventId") = eventId
    receipt("Hash") = finalHash
    receipt("EventType") = Trim$(eventType)
    receipt("Severity") = UCase$(Trim$(severity))
    Set LogPlanningEvent = receipt

CleanExit:
    If internalWriteStarted Then
        EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    End If
    If errorNumber <> 0 Then
        On Error GoTo 0
        Err.Raise errorNumber, errorSource, errorDescription
    End If
    Exit Function

CleanFail:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    If Not alarmRow Is Nothing Then
        On Error Resume Next
        DeleteOwnedPlanningEventTail tblAlarm, ownedRowIndex, eventId, finalHash, True
        If Err.Number = 0 Then
            If refreshView Then Refresh_EventHistory_View True, True
        End If
        If Err.Number <> 0 Then errorDescription = errorDescription & vbCrLf & "ROLLBACK: " & Err.Description
        On Error GoTo 0
    End If
    GoTo CleanExit

End Function


' Supprime une ligne de fin de journal seulement après contrôle du classeur, de sa position et de son identité ; n'efface pas arbitrairement un événement voisin.
Private Sub DeleteOwnedPlanningEventTail(ByVal tbl As ListObject, ByVal ownedRowIndex As Long, _
    ByVal eventId As String, ByVal eventHash As String, Optional ByVal allowIncomplete As Boolean = False)
    Dim last As Range, actualId As String, actualHash As String
    If Not (tbl.Parent.Parent Is ThisWorkbook) Then Err.Raise 5, , "EVENT_WORKBOOK_IDENTITY_MISMATCH"
    If ownedRowIndex < 1 Or tbl.ListRows.Count <> ownedRowIndex Then Err.Raise 5, , "EVENT_TAIL_OWNERSHIP_MISMATCH"
    Set last = tbl.ListRows(ownedRowIndex).Range
    actualId = CStr(last.Cells(1, 1).Value2): actualHash = CStr(last.Cells(1, 8).Value2)
    If actualId <> eventId And Not (allowIncomplete And actualId = "") Then Err.Raise 5, , "EVENT_IDENTITY_MISMATCH"
    If actualHash <> eventHash And Not (allowIncomplete And actualHash = "") Then Err.Raise 5, , "EVENT_HASH_MISMATCH"
    tbl.ListRows(ownedRowIndex).Delete
    If tbl.ListRows.Count <> ownedRowIndex - 1 Then Err.Raise 5, , "EVENT_TAIL_DELETE_FAILED"
End Sub

' The migration owns the following workbook save; only its unsaved tail event
' can be cancelled. Existing ledger rows and ACK records are never rewritten.

' Retire le dernier événement d'import non encore enregistré uniquement si la migration active et le reçu prouvent qu'il lui appartient, puis actualise l'historique.
Public Sub PlanningEvents_DiscardUncommittedMigrationReceipt(ByVal receipt As Object)
    Dim wsAlarm As Worksheet, wsHistory As Worksheet, wsAck As Worksheet
    Dim tbl As ListObject, last As Range, internalWriteStarted As Boolean
    Dim number As Long, origin As String, description As String
    On Error GoTo Failed
    If receipt Is Nothing Then Err.Raise 5, , "MISSING_PENDING_EVENT_RECEIPT"
    If Not Migration_IsRunning() Or ThisWorkbook.Saved Then Err.Raise 5, , "EVENT_ALREADY_COMMITTED_OR_NOT_OWNED"
    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    Set tbl = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    If tbl.ListRows.Count = 0 Then Err.Raise 5, , "PENDING_EVENT_NOT_FOUND"
    Set last = tbl.ListRows(tbl.ListRows.Count).Range
    If CStr(last.Cells(1, 1).Value2) <> CStr(receipt("EventId")) _
        Or CStr(last.Cells(1, 8).Value2) <> CStr(receipt("Hash")) _
        Or CStr(last.Cells(1, 7).Value2) <> "MIGRATION" _
        Or CStr(last.Cells(1, 19).Value2) <> "Migration_ImportFile" Then
        Err.Raise 5, , "PENDING_EVENT_IDENTITY_MISMATCH"
    End If
    DeleteOwnedPlanningEventTail tbl, tbl.ListRows.Count, CStr(receipt("EventId")), CStr(receipt("Hash"))
    Refresh_EventHistory_View True, True
Cleanup:
    If internalWriteStarted Then EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    If number <> 0 Then Err.Raise number, origin, description
    Exit Sub
Failed:
    number = Err.Number: origin = Err.Source: description = Err.Description
    Resume Cleanup
End Sub

' Journalise une collection dans un contexte de workflow et convertit un échec en résultat faux accompagné d'un message, sans laisser ouvert le workflow temporaire qu'elle a créé.
Public Function PlanningEvents_LogConsoleMessagesSafe( _
    ByVal consoleMessages As Collection, _
    ByVal sourceProcedure As String, _
    ByRef errorMessage As String) As Boolean

    Dim temporaryWorkflowStarted As Boolean

    On Error GoTo Fail

    errorMessage = vbNullString

    If consoleMessages Is Nothing Then
        PlanningEvents_LogConsoleMessagesSafe = True
        Exit Function
    End If

    temporaryWorkflowStarted = EnsurePlanningWorkflowStarted(sourceProcedure)

    If IsMacroRunActive() Then
        EnsurePlanningEventRunId sourceProcedure
    Else
        BeginPlanningEventRun sourceProcedure
    End If

    LogPlanningConsoleMessages consoleMessages, sourceProcedure
    PlanningEvents_LogConsoleMessagesSafe = True

CleanExit:
    If temporaryWorkflowStarted Then EndPlanningWorkflow
    Exit Function

Fail:
    Debug.Print "EventHistory logging failed: " & CStr(Err.Number) & "|" & Err.Source & "|" & Err.Description
    errorMessage = PlanningMessageText_Format("DIAG.EVENT_HISTORY.LOG_ERROR")
    PlanningEvents_LogConsoleMessagesSafe = False
    Resume CleanExit

End Function

' Enregistre les messages non encore persistés et attache leurs reçus ; vérifie les reçus déjà présents pour ne pas journaliser deux fois les mêmes éléments. Termine par une demande de projection commune.
Private Sub LogPlanningConsoleMessages( _
    ByVal consoleMessages As Collection, _
    Optional ByVal sourceProcedure As String = "CalcBridge_ShowPlanningConsole")

    Dim perfScope As clsPerfScope


    Dim item As Variant
    Dim severity As String
    Dim eventType As String
    Dim rawMessage As String
    Dim frMessage As String
    Dim enMessage As String
    Dim frDetails As String
    Dim enDetails As String
    Dim historyState As String
    Dim eventHash As String
    Dim semanticArguments As Object
    Dim receipt As Object
    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim internalWriteStarted As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    Set perfScope = Profiler_BeginScope("LogPlanningConsoleMessages", "Event History")

    If consoleMessages Is Nothing Then Exit Sub
    If consoleMessages.Count = 0 Then Exit Sub

    On Error GoTo CleanFail
    BeginPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    internalWriteStarted = True
    EnsurePlanningEventRunId sourceProcedure

    For Each item In consoleMessages
        historyState = PlanningMessage_GetOptionalText(item, "HistoryState")
        If historyState = "PERSISTED" Then
            If Not item.Exists("HistoryReceipt") Then Err.Raise 5, "LogPlanningConsoleMessages", "Missing persistence receipt."
            Set receipt = item("HistoryReceipt")
            If receipt Is Nothing Then Err.Raise 5, "LogPlanningConsoleMessages", "Missing persistence receipt."
            If Len(CStr(receipt("EventId"))) = 0 Or Len(CStr(receipt("Hash"))) = 0 Then _
                Err.Raise 5, "LogPlanningConsoleMessages", "Invalid persistence receipt."
        ElseIf historyState <> "STORE_UNAVAILABLE" Then
            If historyState <> "" And historyState <> "NOT_LOGGED" Then _
                Err.Raise 5, "LogPlanningConsoleMessages", "Unknown message history state."
            severity = NormalizeConsoleEventSeverity(CStr(item("Type")))
            If severity <> "" Then
                rawMessage = CStr(item("Message"))
                SplitConsoleMessageForHistory rawMessage, frMessage, enMessage, frDetails, enDetails
                eventType = PlanningMessage_GetOptionalText(item, "EventType")
                If eventType = "" Then eventType = "CONSOLE_" & severity
                eventHash = PlanningMessage_GetOptionalText(item, "Hash")
                If item.Exists("GroupMembers") Then
                    Set semanticArguments = CreateObject("Scripting.Dictionary")
                    Set semanticArguments("Members") = item("GroupMembers")
                    eventHash = BuildPlanningEventIdentityV2(severity, eventType, "GROUP", "", semanticArguments)
                End If
                Set receipt = LogPlanningEvent( _
                    severity, eventType, eventHash, frMessage, enMessage, frDetails, enDetails, _
                    sourceProcedure, PlanningMessage_GetOptionalText(item, "SourceSheet"), _
                    PlanningMessage_GetOptionalText(item, "SourceTable"), _
                    PlanningMessage_GetOptionalText(item, "TaskId"), _
                    PlanningMessage_GetOptionalText(item, "WBS"), _
                    vbNullString, False)
                Set item("HistoryReceipt") = receipt
                item("HistoryState") = "PERSISTED"
            End If
        End If
    Next item

    Refresh_EventHistory_View True, True

CleanExit:
    If internalWriteStarted Then
        EndPlanningEventInternalWrite wsAlarm, wsHistory, wsAck
    End If
    If errorNumber <> 0 Then
        On Error GoTo 0
        Err.Raise errorNumber, errorSource, errorDescription
    End If
    Exit Sub

CleanFail:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Resume CleanExit

End Sub

' Produit l'empreinte historique d'un message depuis sa signature normalisée ; la procédure d'origine et les détails séparés ne sont pas retenus dans cette signature.
Public Function BuildPlanningEventHash( _
    ByVal severity As String, _
    ByVal eventType As String, _
    ByVal frMessage As String, _
    ByVal enMessage As String, _
    ByVal frDetails As String, _
    ByVal enDetails As String, _
    ByVal sourceProcedure As String, _
    Optional ByVal sourceSheet As String = "", _
    Optional ByVal sourceTable As String = "", _
    Optional ByVal taskId As String = "", _
    Optional ByVal wbsValue As String = "", _
    Optional ByVal taskName As String = "") As String

    Dim rawText As String

    rawText = BuildPlanningEventSignature( _
        severity, eventType, frMessage, enMessage, frDetails, enDetails, _
        sourceSheet, sourceTable, taskId, wbsValue, taskName)

    BuildPlanningEventHash = HashPlanningEventSignature(rawText)

End Function

' Assemble le contexte de tâche, la première ligne utile et les lignes ID, IDS, WBS et TASK des deux langues pour identifier un événement selon le format historique.
Private Function BuildPlanningEventSignature( _
    ByVal severity As String, _
    ByVal eventType As String, _
    ByVal frMessage As String, _
    ByVal enMessage As String, _
    ByVal frDetails As String, _
    ByVal enDetails As String, _
    Optional ByVal sourceSheet As String = "", _
    Optional ByVal sourceTable As String = "", _
    Optional ByVal taskId As String = "", _
    Optional ByVal wbsValue As String = "", _
    Optional ByVal taskName As String = "") As String

    BuildPlanningEventSignature = _
        UCase$(Trim$(severity)) & "|" & _
        UCase$(Trim$(eventType)) & "|" & _
        UCase$(Trim$(sourceSheet)) & "|" & _
        UCase$(Trim$(sourceTable)) & "|" & _
        UCase$(Trim$(taskId)) & "|" & _
        UCase$(Trim$(wbsValue)) & "|" & _
        UCase$(Trim$(taskName)) & "|" & _
        NormalizePlanningEventSignatureText(FirstPlanningEventMessageLine(frMessage)) & "|" & _
        NormalizePlanningEventSignatureText(FirstPlanningEventMessageLine(enMessage)) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(frMessage, "IDS")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(enMessage, "IDS")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(frMessage, "ID")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(enMessage, "ID")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(frMessage, "WBS")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(enMessage, "WBS")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(frMessage, "TASK")) & "|" & _
        NormalizePlanningEventSignatureText(ExtractPlanningEventContextLine(enMessage, "TASK"))

End Function

' Réduit la signature historique en un identifiant EVH numérique ; ce format est distinct de l'identité sémantique SHA-256.
Private Function HashPlanningEventSignature(ByVal rawText As String) As String

    Dim i As Long
    Dim acc As Double
    Dim nextVal As Double

    acc = 5381#
    For i = 1 To Len(rawText)
        nextVal = (acc * 33#) + AscW(Mid$(rawText, i, 1))
        acc = nextVal - (Fix(nextVal / 2147483647#) * 2147483647#)
    Next i

    HashPlanningEventSignature = "EVH-" & Format$(CLng(acc), "0000000000")

End Function

' Retient la première ligne non vide qui n'est pas une ligne de détail préfixée par une flèche, pour constituer la signature historique.
Private Function FirstPlanningEventMessageLine(ByVal value As String) As String

    Dim lines() As String
    Dim i As Long
    Dim txt As String

    txt = Replace(TrimPlanningMessageLineEdges(value), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    lines = Split(txt, vbLf)

    For i = LBound(lines) To UBound(lines)
        If Trim$(lines(i)) <> "" And Left$(Trim$(lines(i)), 2) <> "->" Then
            FirstPlanningEventMessageLine = Trim$(lines(i))
            Exit Function
        End If
    Next i

End Function

' Retrouve la valeur d'une ligne de contexte nommée, en acceptant un espace avant les deux-points.
Private Function ExtractPlanningEventContextLine( _
    ByVal value As String, _
    ByVal labelName As String) As String

    Dim lines() As String
    Dim i As Long
    Dim txt As String
    Dim lineText As String
    Dim labelUpper As String

    txt = Replace(TrimPlanningMessageLineEdges(value), vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    lines = Split(txt, vbLf)
    labelUpper = UCase$(Trim$(labelName))

    For i = LBound(lines) To UBound(lines)
        lineText = Trim$(lines(i))
        If UCase$(Left$(lineText, Len(labelUpper) + 1)) = labelUpper & ":" Then
            ExtractPlanningEventContextLine = Trim$(Mid$(lineText, Len(labelUpper) + 2))
            Exit Function
        End If
        If UCase$(Left$(lineText, Len(labelUpper) + 2)) = labelUpper & " :" Then
            ExtractPlanningEventContextLine = Trim$(Mid$(lineText, Len(labelUpper) + 3))
            Exit Function
        End If
    Next i

End Function

' Uniformise casse, tabulations et espaces répétés des fragments de signature afin de neutraliser leurs différences de présentation.
Private Function NormalizePlanningEventSignatureText(ByVal value As String) As String

    Dim txt As String

    txt = UCase$(TrimPlanningMessageLineEdges(value))
    txt = Replace(txt, vbTab, " ")

    Do While InStr(1, txt, "  ", vbBinaryCompare) > 0
        txt = Replace(txt, "  ", " ")
    Loop

    NormalizePlanningEventSignatureText = Trim$(txt)

End Function

' Ramène ERROR et STOP à la gravité STOP, conserve WARNING et INFO et écarte les types inconnus de la journalisation console.
Private Function NormalizeConsoleEventSeverity(ByVal msgType As String) As String

    Select Case UCase$(Trim$(msgType))
        Case "ERROR", "STOP"
            NormalizeConsoleEventSeverity = "STOP"
        Case "WARNING"
            NormalizeConsoleEventSeverity = "WARNING"
        Case "INFO"
            NormalizeConsoleEventSeverity = "INFO"
        Case Else
            NormalizeConsoleEventSeverity = vbNullString
    End Select

End Function

' Sépare un texte balisé FR/EN en deux messages pour le journal ; sans structure reconnue, réutilise le même texte dans les deux langues et laisse les détails vides.
Private Sub SplitConsoleMessageForHistory( _
    ByVal rawMessage As String, _
    ByRef frMessage As String, _
    ByRef enMessage As String, _
    ByRef frDetails As String, _
    ByRef enDetails As String)

    Dim txt As String
    Dim upperTxt As String
    Dim enPos As Long
    Dim enMarkerLen As Long

    txt = TrimPlanningMessageLineEdges(CStr(rawMessage))
    upperTxt = UCase$(txt)
    frDetails = vbNullString
    enDetails = vbNullString

    If Left$(upperTxt, 3) <> "FR:" Then
        frMessage = txt
        enMessage = txt
        Exit Sub
    End If

    enPos = InStr(1, upperTxt, vbCrLf & "EN:", vbTextCompare)
    enMarkerLen = Len(vbCrLf & "EN:")
    If enPos = 0 Then
        enPos = InStr(1, upperTxt, vbLf & "EN:", vbTextCompare)
        enMarkerLen = Len(vbLf & "EN:")
    End If

    If enPos = 0 Then
        frMessage = txt
        enMessage = txt
        Exit Sub
    End If

    frMessage = TrimPlanningMessageLineEdges(Mid$(txt, 4, enPos - 4))
    enMessage = TrimPlanningMessageLineEdges(Mid$(txt, enPos + enMarkerLen))

End Sub

' Retire uniquement les sauts de ligne au début et à la fin d'un message, sans modifier les espaces ou les lignes de son contenu.
Private Function TrimPlanningMessageLineEdges(ByVal value As String) As String

    Dim txt As String

    txt = CStr(value)

    Do While Len(txt) > 0 And (Left$(txt, 1) = vbCr Or Left$(txt, 1) = vbLf)
        txt = Mid$(txt, 2)
    Loop

    Do While Len(txt) > 0 And (Right$(txt, 1) = vbCr Or Right$(txt, 1) = vbLf)
        txt = Left$(txt, Len(txt) - 1)
    Loop

    TrimPlanningMessageLineEdges = txt

End Function

' Réutilise le regroupement d'événements actif ou en ouvre un lorsque son identifiant manque ou qu'il a été terminé.
Private Sub EnsurePlanningEventRunId(ByVal sourceProcedure As String)

    If Trim$(gPlanningEventRunId) = "" Or Not gPlanningEventRunActive Then
        gPlanningEventRunId = BuildPlanningEventRunId(sourceProcedure)
        gPlanningEventRunActive = True
    End If

End Sub

' Compose l'identifiant de regroupement depuis l'heure courante et, si elle est fournie, la procédure d'origine.
Private Function BuildPlanningEventRunId(ByVal sourceProcedure As String) As String

    BuildPlanningEventRunId = _
        "RUN-" & Format$(Now, "yyyymmdd-hhnnss") & _
        IIf(Trim$(sourceProcedure) = "", "", "-" & Trim$(sourceProcedure))

End Function

' Associe l'horodatage et le rang de la ligne pour nommer un événement du journal.
Private Function BuildPlanningEventId(ByVal rowCount As Long, ByVal eventTs As Date) As String

    BuildPlanningEventId = _
        "EVT-" & Format$(eventTs, "yyyymmdd-hhnnss") & "-" & Format$(rowCount, "000000")

End Function

' Retrouve une feuille d'événements dans le classeur porteur ou la crée en fin de classeur si elle manque.
Private Function EnsurePlanningEventSheet(ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set EnsurePlanningEventSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If EnsurePlanningEventSheet Is Nothing Then
        Set EnsurePlanningEventSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsurePlanningEventSheet.Name = sheetName
    End If

End Function

' Crée une table d'événements avec ses en-têtes ou complète une table existante ; traite aussi l'ancien intitulé de la colonne d'heure de l'historique.
Private Sub EnsurePlanningEventTable( _
    ByVal ws As Worksheet, _
    ByVal tableName As String, _
    ByVal headers As Variant, _
    Optional ByVal headerRow As Long = 1)

    Dim tbl As ListObject
    Dim rng As Range
    Dim i As Long

    On Error Resume Next
    Set tbl = ws.ListObjects(tableName)
    On Error GoTo 0

    If tbl Is Nothing Then
        Set rng = ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, UBound(headers) + 1))
        For i = LBound(headers) To UBound(headers)
            rng.Cells(1, i + 1).value = CStr(headers(i))
        Next i
        Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
        tbl.Name = tableName
    Else
        If tableName = EVENT_HISTORY_TABLE Then MigrateEventHistoryHourHeader tbl
        EnsurePlanningEventTableHeaders tbl, headers
    End If

End Sub

' Remplace l'ancienne colonne Heure par la colonne reconnue du schéma ; si les deux existent, complète les heures manquantes avant de supprimer l'ancienne colonne.
Private Sub MigrateEventHistoryHourHeader(ByVal tbl As ListObject)

    Dim legacyColumn As ListColumn
    Dim hourColumn As ListColumn
    Dim r As Long

    If tbl Is Nothing Then Exit Sub

    On Error Resume Next
    Set legacyColumn = tbl.ListColumns("Heure")
    Set hourColumn = SchemaListColumn(tbl, VTS_TABLE_EVENT_HISTORY, VTS_COL_HOUR)
    On Error GoTo 0

    If legacyColumn Is Nothing Then Exit Sub
    If Not hourColumn Is Nothing Then
        If legacyColumn.Index = hourColumn.Index Then Exit Sub
    End If

    If hourColumn Is Nothing Then
        legacyColumn.Name = "Hour"
        Exit Sub
    End If

    If Not legacyColumn.DataBodyRange Is Nothing And Not hourColumn.DataBodyRange Is Nothing Then
        For r = 1 To tbl.ListRows.Count
            If Trim$(CStr(hourColumn.DataBodyRange.Cells(r, 1).value)) = "" Then
                hourColumn.DataBodyRange.Cells(r, 1).value = legacyColumn.DataBodyRange.Cells(r, 1).value
            End If
        Next r
    End If

    legacyColumn.Delete

End Sub

' Charge une seule fois l'option d'affichage des informations et initialise la langue EVENT lorsqu'elle n'est pas encore connue.
Private Sub EnsureEventHistoryState()

    If Not gEventHistoryShowInfoInitialized Then
        gEventHistoryShowInfo = Settings_GetInfoEnabled()
        gEventHistoryShowInfoInitialized = True
    End If

    If Trim$(gPlanningLanguage) = "" Then _
        gPlanningLanguage = Settings_GetOwnerLanguage("EVENT")

End Sub

' Choisit le message et ses détails dans la langue EVENT, puis les assemble avec une ligne de détail lisible.
Private Function BuildEventHistoryDisplayMessage( _
    ByVal frMessage As String, _
    ByVal enMessage As String, _
    ByVal frDetails As String, _
    ByVal enDetails As String) As String

    Dim msg As String
    Dim details As String

    EnsureEventHistoryState

    If UCase$(Trim$(gPlanningLanguage)) = "EN" Then
        msg = TrimPlanningMessageLineEdges(enMessage)
        details = TrimPlanningMessageLineEdges(enDetails)
    Else
        msg = TrimPlanningMessageLineEdges(frMessage)
        details = TrimPlanningMessageLineEdges(frDetails)
    End If

    If details <> "" Then
        If msg <> "" Then
            msg = msg & vbLf & "-> " & details
        Else
            msg = details
        End If
    End If

    BuildEventHistoryDisplayMessage = msg

End Function

' Indexe les acquittements vrais des gravités WARNING et INFO par gravité, type et empreinte pour les réutiliser pendant la projection.
Private Function BuildEventAckLookup(ByVal tblAck As ListObject) As Object

    Dim lookup As Object
    Dim r As Long
    Dim severity As String
    Dim eventType As String
    Dim eventHash As String

    Set lookup = CreateObject("Scripting.Dictionary")

    If tblAck Is Nothing Then
        Set BuildEventAckLookup = lookup
        Exit Function
    End If

    If tblAck.DataBodyRange Is Nothing Then
        Set BuildEventAckLookup = lookup
        Exit Function
    End If

    For r = 1 To tblAck.ListRows.Count
        severity = UCase$(Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY).Index).value)))
        eventType = Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EVENT_TYPE).Index).value))
        eventHash = Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_HASH).Index).value))

        If (severity = "WARNING" Or severity = "INFO") And IsTruthy(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED).Index).value) Then
            If eventType <> "" And eventHash <> "" Then
                lookup(BuildEventAckKey(severity, eventType, eventHash)) = True
            End If
        End If
    Next r

    Set BuildEventAckLookup = lookup

End Function

' Recherche l'identité complète d'un avertissement ou d'une information dans l'index d'acquittement ; les erreurs bloquantes ne sont pas acquittables.
Private Function IsEventAcknowledged( _
    ByVal ackLookup As Object, _
    ByVal severity As String, _
    ByVal eventType As String, _
    ByVal eventHash As String) As Boolean

    If ackLookup Is Nothing Then Exit Function
    If UCase$(Trim$(severity)) <> "WARNING" And UCase$(Trim$(severity)) <> "INFO" Then Exit Function
    If Trim$(eventType) = "" Then Exit Function
    If Trim$(eventHash) = "" Then Exit Function

    IsEventAcknowledged = ackLookup.Exists(BuildEventAckKey(severity, eventType, eventHash))

End Function

' Forme la clé d'acquittement avec gravité et type uniformisés, tout en conservant la casse de l'empreinte.
Private Function BuildEventAckKey( _
    ByVal severity As String, _
    ByVal eventType As String, _
    ByVal eventHash As String) As String

    BuildEventAckKey = _
        UCase$(Trim$(severity)) & "|" & _
        UCase$(Trim$(eventType)) & "|" & _
        Trim$(eventHash)

End Function

' Considère un groupe comme acquitté seulement s'il contient au moins un jeton valide et si chacun de ses jetons est retrouvé dans la gravité demandée.
Private Function ArePlanningWarningAckTokensAcknowledged( _
    ByVal ackLookup As Object, _
    ByVal ackTokens As String, _
    Optional ByVal severity As String = "WARNING") As Boolean

    Dim tokens() As String
    Dim oneToken As Variant
    Dim parts() As String
    Dim eventType As String
    Dim eventHash As String
    Dim foundToken As Boolean

    If ackLookup Is Nothing Then Exit Function

    tokens = Split(ackTokens, ";")

    For Each oneToken In tokens
        If Trim$(CStr(oneToken)) <> "" Then
            parts = Split(CStr(oneToken), "|")
            If UBound(parts) <> 1 Then Exit Function

            eventType = Trim$(parts(0))
            eventHash = Trim$(parts(1))
            If eventType = "" Or eventHash = "" Then Exit Function

            foundToken = True
            If Not ackLookup.Exists(BuildEventAckKey(severity, eventType, eventHash)) Then
                ArePlanningWarningAckTokensAcknowledged = False
                Exit Function
            End If
        End If
    Next oneToken

    ArePlanningWarningAckTokensAcknowledged = foundToken

End Function

' Crée ou actualise la ligne d'acquittement d'un jeton avec utilisateur, date et messages bilingues ; complète si possible le contexte de tâche depuis le journal.
Private Sub UpsertPlanningWarningAckToken( _
    ByVal ackToken As String, _
    ByVal item As Variant)

    Dim tblAck As ListObject
    Dim parts() As String
    Dim eventType As String
    Dim eventHash As String
    Dim r As Long
    Dim targetRow As ListRow
    Dim rawMessage As String
    Dim frMessage As String
    Dim enMessage As String
    Dim frDetails As String
    Dim enDetails As String
    Dim wbsValue As String
    Dim taskName As String
    Dim severity As String

    severity = NormalizeConsoleEventSeverity(CStr(item("Type")))

    parts = Split(CStr(ackToken), "|")
    If UBound(parts) <> 1 Then Exit Sub

    eventType = Trim$(parts(0))
    eventHash = Trim$(parts(1))
    If eventType = "" Or eventHash = "" Then Exit Sub

    rawMessage = PlanningMessage_GetOptionalText(item, "Message")
    SplitConsoleMessageForHistory rawMessage, frMessage, enMessage, frDetails, enDetails
    wbsValue = NormalizeWBS(ExtractPlanningEventContextLine(frMessage, "WBS"))
    taskName = ExtractPlanningEventContextLine(frMessage, "Task")
    If taskName = "" Then taskName = ExtractPlanningEventContextLine(enMessage, "Task")

    Set tblAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET).ListObjects(EVENT_ACK_TABLE)
    If taskName = "" Then taskName = FindEventTaskNameFromAlarm(eventType, eventHash)
    If wbsValue = "" Then wbsValue = NormalizeWBS(FindEventWbsFromAlarm(eventType, eventHash))

    If Not tblAck.DataBodyRange Is Nothing Then
        For r = 1 To tblAck.ListRows.Count
            If UCase$(Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY).Index).value))) = severity And _
               UCase$(Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EVENT_TYPE).Index).value))) = UCase$(eventType) And _
               Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_HASH).Index).value)) = eventHash Then

                Set targetRow = tblAck.ListRows(r)
                Exit For
            End If
        Next r
    End If

    If targetRow Is Nothing Then Set targetRow = tblAck.ListRows.Add

    With targetRow.Range
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_HASH).Index).value = eventHash
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY).Index).value = severity
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EVENT_TYPE).Index).value = eventType
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED).Index).value = True
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED_AT).Index).value = Now
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED_BY).Index).value = Environ$("USERNAME")
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_WBS).Index).value = wbsValue
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_TASK_NAME).Index).value = taskName
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_FR_MESSAGE).Index).value = frMessage
        .Cells(1, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EN_MESSAGE).Index).value = enMessage
    End With

End Sub

' Recherche à rebours le nom de tâche du dernier avertissement portant le type et l'empreinte demandés.
Private Function FindEventTaskNameFromAlarm( _
    ByVal eventType As String, _
    ByVal eventHash As String) As String

    Dim tblAlarm As ListObject
    Dim r As Long

    On Error GoTo SafeExit

    Set tblAlarm = ThisWorkbook.Worksheets(CALC_ALARM_SHEET).ListObjects(CALC_ALARM_TABLE)
    If tblAlarm.DataBodyRange Is Nothing Then Exit Function

    For r = tblAlarm.ListRows.Count To 1 Step -1
        If UCase$(Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Severity").Index).value))) = "WARNING" And _
           UCase$(Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Event Type").Index).value))) = UCase$(Trim$(eventType)) And _
           Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Hash").Index).value)) = Trim$(eventHash) Then

            FindEventTaskNameFromAlarm = Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Task Name").Index).value))
            Exit Function
        End If
    Next r

SafeExit:
End Function

' Recherche à rebours la WBS du dernier avertissement correspondant pour compléter une ligne d'acquittement.
Private Function FindEventWbsFromAlarm( _
    ByVal eventType As String, _
    ByVal eventHash As String) As String

    Dim tblAlarm As ListObject
    Dim r As Long

    On Error GoTo SafeExit

    Set tblAlarm = ThisWorkbook.Worksheets(CALC_ALARM_SHEET).ListObjects(CALC_ALARM_TABLE)
    If tblAlarm.DataBodyRange Is Nothing Then Exit Function

    For r = tblAlarm.ListRows.Count To 1 Step -1
        If UCase$(Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Severity").Index).value))) = "WARNING" And _
           UCase$(Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Event Type").Index).value))) = UCase$(Trim$(eventType)) And _
           Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("Hash").Index).value)) = Trim$(eventHash) Then

            FindEventWbsFromAlarm = Trim$(CStr(tblAlarm.DataBodyRange.Cells(r, tblAlarm.ListColumns("WBS").Index).value))
            Exit Function
        End If
    Next r

SafeExit:
End Function

' Supprime toutes les lignes d'acquittement correspondant au jeton et à la gravité fournis, en parcourant la table depuis la fin.
Private Sub RemovePlanningWarningAckToken(ByVal ackToken As String, Optional ByVal severity As String = "WARNING")

    Dim tblAck As ListObject
    Dim parts() As String
    Dim eventType As String
    Dim eventHash As String
    Dim r As Long

    parts = Split(CStr(ackToken), "|")
    If UBound(parts) <> 1 Then Exit Sub

    eventType = Trim$(parts(0))
    eventHash = Trim$(parts(1))
    If eventType = "" Or eventHash = "" Then Exit Sub

    Set tblAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET).ListObjects(EVENT_ACK_TABLE)
    If tblAck.DataBodyRange Is Nothing Then Exit Sub

    For r = tblAck.ListRows.Count To 1 Step -1
        If UCase$(Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY).Index).value))) = severity And _
           UCase$(Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EVENT_TYPE).Index).value))) = UCase$(eventType) And _
           Trim$(CStr(tblAck.DataBodyRange.Cells(r, SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_HASH).Index).value)) = eventHash Then

            tblAck.ListRows(r).Delete
        End If
    Next r

End Sub

' Lit un champ facultatif du message comme texte nettoyé ; une clé absente ou illisible donne une chaîne vide.
Private Function PlanningMessage_GetOptionalText( _
    ByVal item As Variant, _
    ByVal keyName As String) As String

    On Error Resume Next
    PlanningMessage_GetOptionalText = Trim$(CStr(item(keyName)))
    On Error GoTo 0

End Function

' Interprète un booléen ou les saisies TRUE, YES, OUI et 1 comme un acquittement vrai.
Private Function IsTruthy(ByVal value As Variant) As Boolean

    Dim txt As String

    If VarType(value) = vbBoolean Then
        IsTruthy = CBool(value)
        Exit Function
    End If

    txt = UCase$(Trim$(CStr(value)))
    IsTruthy = (txt = "TRUE" Or txt = "YES" Or txt = "OUI" Or txt = "1")

End Function

' Ajoute les colonnes requises qui manquent à une table d'événements sans réordonner ses colonnes existantes.
Private Sub EnsurePlanningEventTableHeaders(ByVal tbl As ListObject, ByVal headers As Variant)

    Dim i As Long
    Dim headerName As String

    For i = LBound(headers) To UBound(headers)
        headerName = CStr(headers(i))
        If Not TableHasColumn(tbl, headerName) Then tbl.ListColumns.Add.Name = headerName
    Next i

End Sub

' Teste la présence d'une colonne nommée sans faire remonter l'erreur Excel lorsqu'elle manque.
Private Function TableHasColumn(ByVal tbl As ListObject, ByVal columnName As String) As Boolean

    On Error Resume Next
    TableHasColumn = Not tbl.ListColumns(columnName) Is Nothing
    On Error GoTo 0

End Function

' Applique formats de texte, dates et heures aux trois tables et colore l'historique par groupes de gravité. Ajuste les largeurs tout en réservant une colonne large aux messages.
Private Sub ApplyPlanningEventFormats( _
    ByVal tblAlarm As ListObject, _
    ByVal tblHistory As ListObject, _
    ByVal tblAck As ListObject)

    Dim r As Long
    Dim sev As String
    Dim dateFormat As String
    Dim dateTimeFormat As String
    Dim severityValues As Variant
    Dim rowCount As Long, groupStart As Long, groupColor As Long, nextColor As Long
    Dim severityIndex As Long, formatRange As Range

    On Error Resume Next

    dateFormat = Settings_GetDateNumberFormat()
    dateTimeFormat = Settings_GetDateTimeNumberFormat()

    tblAlarm.ListColumns("Event ID").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Run ID").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Severity").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Event Type").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Hash").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Sheet").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Table").Range.NumberFormat = "@"
    tblAlarm.ListColumns("ID").Range.NumberFormat = "@"
    tblAlarm.ListColumns("WBS").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Task Name").Range.NumberFormat = "@"
    tblAlarm.ListColumns("FR Message").Range.NumberFormat = "@"
    tblAlarm.ListColumns("EN Message").Range.NumberFormat = "@"
    tblAlarm.ListColumns("FR Details").Range.NumberFormat = "@"
    tblAlarm.ListColumns("EN Details").Range.NumberFormat = "@"
    tblAlarm.ListColumns("Source Procedure").Range.NumberFormat = "@"

    If Not tblAlarm.DataBodyRange Is Nothing Then
        tblAlarm.ListColumns("Timestamp").DataBodyRange.NumberFormat = "dd/mm/yyyy hh:mm:ss"
        tblAlarm.ListColumns("Date").DataBodyRange.NumberFormat = "dd/mm/yyyy"
        tblAlarm.ListColumns("Time").DataBodyRange.NumberFormat = "hh:mm:ss"
    End If

    SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_SEVERITY).Range.NumberFormat = "@"
    SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_MESSAGE).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_HASH).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EVENT_TYPE).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED_BY).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_COMMENT).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_WBS).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_TASK_NAME).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_FR_MESSAGE).Range.NumberFormat = "@"
    SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_EN_MESSAGE).Range.NumberFormat = "@"

    If Not tblHistory.DataBodyRange Is Nothing Then
        SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_DATE).DataBodyRange.NumberFormat = dateFormat
        SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_HOUR).DataBodyRange.NumberFormat = "hh:mm:ss"
        SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_MESSAGE).DataBodyRange.WrapText = True

        rowCount = tblHistory.ListRows.Count
        severityIndex = SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_SEVERITY).Index
        severityValues = tblHistory.DataBodyRange.Value2
        groupStart = 1
        For r = 1 To rowCount + 1
            nextColor = -1
            If r <= rowCount Then sev = UCase$(Trim$(CStr(severityValues(r, severityIndex)))) Else sev = ""
            Select Case sev
                Case "ERROR", "STOP"
                    nextColor = RGB(255, 235, 238)
                Case "WARNING"
                    nextColor = RGB(255, 248, 225)
                Case "INFO"
                    nextColor = RGB(235, 242, 250)
            End Select
            If r = 1 Then groupColor = nextColor
            If nextColor <> groupColor Or r > rowCount Then
                Set formatRange = tblHistory.DataBodyRange.Rows(groupStart).Resize(r - groupStart, tblHistory.ListColumns.Count)
                If groupColor = -1 Then
                    formatRange.Interior.Pattern = xlNone
                Else
                    formatRange.Interior.Color = groupColor
                End If
                Profiler_RecordCounter "EventHistoryStyleBatches", 1
                groupStart = r: groupColor = nextColor
            End If
        Next r
    End If

    If Not tblAck.DataBodyRange Is Nothing Then
        SchemaListColumn(tblAck, VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED_AT).DataBodyRange.NumberFormat = dateTimeFormat
    End If

    tblAlarm.Range.Columns.AutoFit
    tblHistory.Range.Columns.AutoFit
    tblAck.Range.Columns.AutoFit
    SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_MESSAGE).Range.ColumnWidth = 72
    SchemaListColumn(tblHistory, VTS_TABLE_EVENT_HISTORY, VTS_COL_MESSAGE).Range.WrapText = True
    tblHistory.Range.VerticalAlignment = xlTop
    tblAck.Range.VerticalAlignment = xlTop
    tblHistory.Range.EntireRow.Hidden = False

    On Error GoTo 0

End Sub

' Supprime les six formes des anciens interrupteurs d'information et de langue ; cette procédure ne recrée pas de commandes.
Private Sub EnsureEventHistoryToggleShapes(ByVal ws As Worksheet)

    On Error Resume Next
    ws.Shapes(EVENT_HISTORY_INFO_LABEL).Delete
    ws.Shapes(EVENT_HISTORY_INFO_BG).Delete
    ws.Shapes(EVENT_HISTORY_INFO_KNOB).Delete
    ws.Shapes(EVENT_HISTORY_LANG_LABEL).Delete
    ws.Shapes(EVENT_HISTORY_LANG_BG).Delete
    ws.Shapes(EVENT_HISTORY_LANG_KNOB).Delete
    On Error GoTo 0

End Sub

' Installe les commandes de nettoyage de l'historique et des acquittements avec leurs libellés localisés et leurs macros respectives.
Private Sub EnsureEventHistoryCommandButtons( _
    ByVal wsHistory As Worksheet, _
    ByVal wsAck As Worksheet)

    AddEventHistoryCommandButton _
        wsHistory, EVENT_HISTORY_CLEAR_BUTTON, _
        TextCatalog_Get("EVENT_HISTORY.COMMAND.CLEAR_HISTORY", EventHistory_CurrentLanguage()), _
        wsHistory.Range("A2").Left, wsHistory.Range("A2").Top + 2, _
        wsHistory.Range("A2:C2").Width, 18, "ClearPlanningEventHistory"

    AddEventHistoryCommandButton _
        wsAck, EVENT_ACK_CLEAR_BUTTON, _
        TextCatalog_Get("EVENT_HISTORY.COMMAND.CLEAR_ACK", EventHistory_CurrentLanguage()), _
        wsAck.Range("A1").Left + 4, wsAck.Range("A1").Top + 2, _
        154, 18, "ClearPlanningWarningAcknowledgements"

End Sub

' Crée ou remet en place un bouton de commande, son texte, son apparence et sa liaison à la macro fournie.
Private Sub AddEventHistoryCommandButton( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal caption As String, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal widthVal As Double, _
    ByVal heightVal As Double, _
    ByVal macroName As String)

    Dim shp As Shape

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, widthVal, heightVal)
        shp.Name = shapeName
    End If

    shp.Left = leftPos
    shp.Top = topPos
    shp.Width = widthVal
    shp.Height = heightVal
    shp.OnAction = macroName
    shp.Placement = xlMove
    shp.Adjustments.item(1) = 0.2
    shp.Fill.ForeColor.RGB = RGB(245, 245, 245)
    shp.Line.ForeColor.RGB = RGB(160, 160, 160)
    shp.Line.Weight = 0.75
    shp.Shadow.Visible = msoFalse
    shp.TextFrame2.TextRange.Text = caption
    shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
    shp.TextFrame2.MarginLeft = 6
    shp.TextFrame2.MarginRight = 6
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
    shp.TextFrame2.TextRange.Font.Size = 8
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(55, 55, 55)

End Sub

' Synchronise les anciens interrupteurs encore présents avec les états d'information et de langue ; n'en crée aucun s'ils ont été retirés.
Private Sub RefreshEventHistoryToggleVisuals(ByVal ws As Worksheet)

    Dim shpInfoBg As Shape
    Dim shpInfoKnob As Shape
    Dim shpInfoLabel As Shape
    Dim shpLangBg As Shape
    Dim shpLangKnob As Shape
    Dim shpLangLabel As Shape
    Dim langIsEN As Boolean

    EnsureEventHistoryState

    On Error Resume Next
    Set shpInfoBg = ws.Shapes(EVENT_HISTORY_INFO_BG)
    Set shpInfoKnob = ws.Shapes(EVENT_HISTORY_INFO_KNOB)
    Set shpInfoLabel = ws.Shapes(EVENT_HISTORY_INFO_LABEL)
    Set shpLangBg = ws.Shapes(EVENT_HISTORY_LANG_BG)
    Set shpLangKnob = ws.Shapes(EVENT_HISTORY_LANG_KNOB)
    Set shpLangLabel = ws.Shapes(EVENT_HISTORY_LANG_LABEL)
    On Error GoTo 0

    If Not shpInfoBg Is Nothing Then FormatEventHistoryToggleTrack shpInfoBg, gEventHistoryShowInfo
    If Not shpInfoKnob Is Nothing Then PositionEventHistoryToggleKnob shpInfoKnob, shpInfoBg, gEventHistoryShowInfo
    If Not shpInfoLabel Is Nothing Then FormatEventHistoryToggleLabel shpInfoLabel, gEventHistoryShowInfo

    langIsEN = (UCase$(Trim$(gPlanningLanguage)) = "EN")
    If Not shpLangBg Is Nothing Then FormatEventHistoryToggleTrack shpLangBg, langIsEN
    If Not shpLangKnob Is Nothing Then PositionEventHistoryToggleKnob shpLangKnob, shpLangBg, langIsEN
    If Not shpLangLabel Is Nothing Then FormatEventHistoryToggleLabel shpLangLabel, True

End Sub

' Crée ou repositionne un libellé cliquable d'interrupteur et lui applique la présentation commune.
Private Sub AddEventHistoryToggleLabel( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal caption As String, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal widthVal As Double, _
    ByVal heightVal As Double, _
    ByVal macroName As String)

    Dim shp As Shape

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, leftPos, topPos, widthVal, heightVal)
        shp.Name = shapeName
    End If

    shp.Left = leftPos
    shp.Top = topPos
    shp.Width = widthVal
    shp.Height = heightVal
    shp.TextFrame2.TextRange.Text = caption
    shp.OnAction = macroName
    shp.Placement = xlMove
    FormatEventHistoryToggleLabel shp, True

End Sub

' Crée ou repositionne la piste arrondie d'un interrupteur et la rattache à la macro demandée.
Private Sub AddEventHistoryToggleTrack( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal widthVal As Double, _
    ByVal heightVal As Double, _
    ByVal macroName As String)

    Dim shp As Shape

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, widthVal, heightVal)
        shp.Name = shapeName
    End If

    shp.Left = leftPos
    shp.Top = topPos
    shp.Width = widthVal
    shp.Height = heightVal
    shp.OnAction = macroName
    shp.Placement = xlMove
    shp.Adjustments.item(1) = 0.5

End Sub

' Prépare le curseur circulaire d'un interrupteur avec sa taille et son action ; sa position horizontale est ensuite réglée selon l'état.
Private Sub AddEventHistoryToggleKnob( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal knobSize As Double, _
    ByVal macroName As String)

    Dim shp As Shape

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddShape(msoShapeOval, leftPos, topPos, knobSize, knobSize)
        shp.Name = shapeName
        shp.Left = leftPos
        shp.Top = topPos
    End If

    shp.Width = knobSize
    shp.Height = knobSize
    shp.OnAction = macroName
    shp.Placement = xlMove
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Line.ForeColor.RGB = RGB(150, 150, 150)
    shp.Line.Weight = 0.75
    shp.Shadow.Visible = msoFalse

End Sub

' Colore la piste en bleu lorsqu'elle est active et en gris sinon, avec un contour cohérent.
Private Sub FormatEventHistoryToggleTrack(ByVal shp As Shape, ByVal isOn As Boolean)

    shp.Line.Weight = 1
    shp.Shadow.Visible = msoFalse

    If isOn Then
        shp.Fill.ForeColor.RGB = RGB(68, 114, 196)
        shp.Line.ForeColor.RGB = RGB(68, 114, 196)
    Else
        shp.Fill.ForeColor.RGB = RGB(230, 230, 230)
        shp.Line.ForeColor.RGB = RGB(170, 170, 170)
    End If

End Sub

' Présente le libellé sans fond ni bordure et adapte sa couleur à l'état d'activation.
Private Sub FormatEventHistoryToggleLabel(ByVal shp As Shape, ByVal isOn As Boolean)

    shp.Line.Visible = msoFalse
    shp.Fill.Visible = msoFalse
    shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
    shp.TextFrame2.MarginLeft = 0
    shp.TextFrame2.MarginRight = 0
    shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
    shp.TextFrame2.TextRange.Font.Size = 9
    shp.TextFrame2.TextRange.Font.Bold = msoTrue

    If isOn Then
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(68, 114, 196)
    Else
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(90, 90, 90)
    End If

End Sub

' Centre le curseur dans la hauteur de sa piste et le place à droite ou à gauche selon l'état.
Private Sub PositionEventHistoryToggleKnob(ByVal knob As Shape, ByVal track As Shape, ByVal isOn As Boolean)

    If track Is Nothing Then Exit Sub

    knob.Top = track.Top + ((track.Height - knob.Height) / 2)
    If isOn Then
        knob.Left = track.Left + track.Width - knob.Width - 2
    Else
        knob.Left = track.Left + 2
    End If

End Sub

' Retire la forme nommée de la feuille sans signaler d'erreur si elle est déjà absente.
Private Sub DeleteEventHistoryShapeIfExists(ByVal ws As Worksheet, ByVal shapeName As String)

    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0

End Sub

' Supprime les lignes de données d'une table d'événements tout en gardant sa structure et ses en-têtes.
Private Sub ClearPlanningEventTableRows(ByVal tbl As ListObject)

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    tbl.DataBodyRange.Delete

End Sub

' Indique si une écriture interne imbriquée est en cours, afin que les événements de feuille ne l'annulent pas comme une saisie utilisateur.
Public Function IsPlanningEventInternalWriteActive() As Boolean

    IsPlanningEventInternalWriteActive = (gEventHistoryInternalWriteDepth > 0)

End Function

' Entre dans une écriture interne et fournit les trois feuilles après préparation éventuelle de leur infrastructure ; annule son incrément de garde si l'accès échoue.
Private Sub BeginPlanningEventInternalWrite( _
    ByRef wsAlarm As Worksheet, _
    ByRef wsHistory As Worksheet, _
    ByRef wsAck As Worksheet)

    Dim failureNumber As Long
    Dim failureDescription As String
    Dim failureSource As String

    gEventHistoryInternalWriteDepth = gEventHistoryInternalWriteDepth + 1
    On Error GoTo Failed

    If Not IsPlanningEventInfrastructureReady() Then
        EnsurePlanningEventHistoryInfrastructure
    End If

    Set wsAlarm = ThisWorkbook.Worksheets(CALC_ALARM_SHEET)
    Set wsHistory = ThisWorkbook.Worksheets(EVENT_HISTORY_SHEET)
    Set wsAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET)
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    failureSource = Err.Source
    gEventHistoryInternalWriteDepth = gEventHistoryInternalWriteDepth - 1
    Err.Raise failureNumber, failureSource, failureDescription

End Sub

' Relâche un niveau du garde d'écriture interne sans laisser son compteur devenir négatif.
Private Sub EndPlanningEventInternalWrite( _
    ByVal wsAlarm As Worksheet, _
    ByVal wsHistory As Worksheet, _
    ByVal wsAck As Worksheet)

    If gEventHistoryInternalWriteDepth <= 0 Then
        gEventHistoryInternalWriteDepth = 0
        Exit Sub
    End If

    gEventHistoryInternalWriteDepth = gEventHistoryInternalWriteDepth - 1

End Sub

' Contrôle la présence des trois tables et de quelques colonnes repères avant d'éviter une nouvelle préparation ; ce contrôle n'est pas une validation exhaustive du schéma.
Private Function IsPlanningEventInfrastructureReady() As Boolean

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAlarm As ListObject
    Dim tblHistory As ListObject
    Dim tblAck As ListObject
    Dim historyColumns As Object
    Dim ackColumns As Object

    On Error GoTo SafeExit

    Set wsAlarm = ThisWorkbook.Worksheets(CALC_ALARM_SHEET)
    Set wsHistory = ThisWorkbook.Worksheets(EVENT_HISTORY_SHEET)
    Set wsAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET)
    Set tblAlarm = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    Set tblHistory = wsHistory.ListObjects(EVENT_HISTORY_TABLE)
    Set tblAck = wsAck.ListObjects(EVENT_ACK_TABLE)
    Set historyColumns = SchemaBuildColumnKeyMap(tblHistory, VTS_TABLE_EVENT_HISTORY)
    Set ackColumns = SchemaBuildColumnKeyMap(tblAck, VTS_TABLE_EVENT_ACK)

    IsPlanningEventInfrastructureReady = _
        TableHasColumn(tblAlarm, "Event ID") And _
        TableHasColumn(tblAlarm, "Source Procedure") And _
        historyColumns.Exists(VTS_COL_ACKNOWLEDGED) And _
        ackColumns.Exists(VTS_COL_HASH) And _
        ackColumns.Exists(VTS_COL_EN_MESSAGE)

SafeExit:
End Function

' Définit l'ordre des dix-neuf colonnes techniques du journal, dont les textes bilingues et la procédure d'origine.
Private Function CalcAlarmHeaders() As Variant

    CalcAlarmHeaders = Array( _
        "Event ID", _
        "Run ID", _
        "Timestamp", _
        "Date", _
        "Time", _
        "Severity", _
        "Event Type", _
        "Hash", _
        "Acknowledged", _
        "Sheet", _
        "Table", _
        "ID", _
        "WBS", _
        "Task Name", _
        "FR Message", _
        "EN Message", _
        "FR Details", _
        "EN Details", _
        "Source Procedure")

End Function

' Fournit les cinq titres visibles de l'historique dans la langue physique reconnue par le schéma.
Private Function EventHistoryHeaders() As Variant

    EventHistoryHeaders = Array( _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_HISTORY, VTS_COL_DATE), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_HISTORY, VTS_COL_HOUR), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_HISTORY, VTS_COL_SEVERITY), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_HISTORY, VTS_COL_MESSAGE), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_HISTORY, VTS_COL_ACKNOWLEDGED))

End Function

' Fournit les titres localisés de la liste d'acquittements, y compris identité, auteur, contexte et messages bilingues.
Private Function EventAckHeaders() As Variant

    EventAckHeaders = Array( _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_HASH), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_SEVERITY), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_EVENT_TYPE), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED_AT), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_ACKNOWLEDGED_BY), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_COMMENT), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_WBS), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_TASK_NAME), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_FR_MESSAGE), _
        SchemaCurrentColumnTitle(VTS_TABLE_EVENT_ACK, VTS_COL_EN_MESSAGE))

End Function

' Vide les données des tables d'événements présentes sans créer l'infrastructure manquante ; efface aussi les acquittements.
Public Sub EventHistory_ResetRuntimeStorage()

    Dim wsAlarm As Worksheet
    Dim wsHistory As Worksheet
    Dim wsAck As Worksheet
    Dim tblAlarm As ListObject
    Dim tblHistory As ListObject
    Dim tblAck As ListObject

    On Error Resume Next
    Set wsAlarm = ThisWorkbook.Worksheets(CALC_ALARM_SHEET)
    Set wsHistory = ThisWorkbook.Worksheets(EVENT_HISTORY_SHEET)
    Set wsAck = ThisWorkbook.Worksheets(EVENT_ACK_SHEET)
    If Not wsAlarm Is Nothing Then Set tblAlarm = wsAlarm.ListObjects(CALC_ALARM_TABLE)
    If Not wsHistory Is Nothing Then Set tblHistory = wsHistory.ListObjects(EVENT_HISTORY_TABLE)
    If Not wsAck Is Nothing Then Set tblAck = wsAck.ListObjects(EVENT_ACK_TABLE)
    On Error GoTo 0

    If Not tblAlarm Is Nothing Then ClearPlanningEventTableRows tblAlarm
    If Not tblHistory Is Nothing Then ClearPlanningEventTableRows tblHistory
    If Not tblAck Is Nothing Then ClearPlanningEventTableRows tblAck

End Sub


' Désigne pour le tutoriel les colonnes de gravité à acquittement et au plus cinq événements, seulement si l'historique contient des données.
Public Function EventHistory_TutorialMessagesTarget() As Range
    Dim tbl As ListObject
    Dim firstColumn As Range
    Dim lastColumn As Range
    Dim count As Long
    On Error GoTo Missing
    Set tbl = ThisWorkbook.Worksheets(EVENT_HISTORY_SHEET).ListObjects(EVENT_HISTORY_TABLE)
    If tbl.DataBodyRange Is Nothing Then Exit Function
    Set firstColumn = SchemaListColumn(tbl, VTS_TABLE_EVENT_HISTORY, VTS_COL_SEVERITY).Range.Cells(1, 1)
    Set lastColumn = SchemaListColumn(tbl, VTS_TABLE_EVENT_HISTORY, VTS_COL_ACKNOWLEDGED).Range.Cells(1, 1)
    count = tbl.ListRows.Count
    If count > 5 Then count = 5
    Set EventHistory_TutorialMessagesTarget = tbl.Parent.Range(firstColumn, lastColumn.Offset(count, 0))
Missing:
End Function
